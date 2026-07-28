#!/usr/bin/env python3
"""
azure_storage_hybrid_report.py
==============================
Hybrid Approach for Azure Storage Reporting:
- Capacity: Uses `az graph query` CLI subprocess (Fixed exact path)
- IOPS/Throughput/Latency: Uses Azure Monitor SDK
- Quotas: Uses Azure Storage SDK for Premium FileShares
"""

import json
import sys
import subprocess
import warnings
import logging
from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path

import pandas as pd
from tqdm import tqdm

from azure.identity import DefaultAzureCredential
from azure.mgmt.subscription import SubscriptionClient
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.core.exceptions import HttpResponseError

warnings.filterwarnings("ignore")
logging.basicConfig(
    level=logging.WARNING,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)


# ═══════════════════════════════════════════════════════════════════════════
# ▌ CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════

# =========================================================================
# EXACT PATH FROM YOUR MACHINE (WITH .exe EXTENSION)
# =========================================================================
AZ_CLI_PATH = "az"
# =========================================================================

END_TIME    = datetime.now(timezone.utc)
START_TIME  = END_TIME - timedelta(days=30)
INTERVAL    = "PT1H"
MAX_WORKERS = 10
TOP_N       = 20
OUTPUT_DIR  = Path(__file__).parent

# ── Metric namespaces for Azure Monitor ──────────────────────────────────
NS_ACCOUNT  = "Microsoft.Storage/storageAccounts"
NS_FALLBACK = [
    "Microsoft.Storage/storageAccounts/blobServices",
    "Microsoft.Storage/storageAccounts/fileServices",
    "Microsoft.Storage/storageAccounts/tableServices",
    "Microsoft.Storage/storageAccounts/queueServices",
]

# ── SKU performance limits: (max_iops, max_throughput_MBps) ─────────────
SKU_LIMITS = {
    "Premium_LRS":     (20_000,  200),
    "Premium_ZRS":     (20_000,  200),
    "PremiumV2_LRS":   (80_000, 1_200),
    "PremiumV2_ZRS":   (80_000, 1_200),
    "Standard_LRS":    (20_000,   60),
    "Standard_GRS":    (20_000,   60),
    "Standard_RAGRS":  (20_000,   60),
    "Standard_ZRS":    (20_000,   60),
    "Standard_GZRS":   (20_000,   60),
    "Standard_RAGZRS": (20_000,   60),
    "StandardV2_LRS":  (20_000,   60),
    "StandardV2_GRS":  (20_000,   60),
}
DEFAULT_IOPS_LIMIT      = 20_000
DEFAULT_THROUGHPUT_MBPS =     60

# ── Thresholds ───────────────────────────────────────────────────────────
LATENCY_BASELINE_MS   = 10
LATENCY_HIGH_MS       = 100
LATENCY_CRITICAL_MS   = 1_000
IOPS_CRITICAL_PCT     = 100
IOPS_HIGH_PCT         =  80
THROUGHPUT_HIGH_PCT   =  80
CAPACITY_CRITICAL_PCT =  90
CAPACITY_HIGH_PCT     =  80

# ── Correct aggregation type per metric ─────────────────────────────────
METRIC_AGG = {
    "Transactions":         "Count",
    "Ingress":              "Total",
    "Egress":               "Total",
    "SuccessE2ELatency":    "Average",
    "SuccessServerLatency": "Average",
}

# ═══════════════════════════════════════════════════════════════════════════
# ▌ RECOMMENDATION GENERATORS
# ═══════════════════════════════════════════════════════════════════════════

def rec_iops(pct, name):
    if pct is None:
        return "NO METRICS DATA: Diagnostic settings missing in Azure Monitor"
    if pct > IOPS_CRITICAL_PCT:
        return f"CRITICAL: Peak IOPS exceeds limit ({pct:.1f}%). Upgrade SKU or shard load for {name}."
    if pct > IOPS_HIGH_PCT:
        return f"HIGH: Approaching IOPS limit ({pct:.1f}%). Schedule capacity review."
    if pct > 60:
        return f"MEDIUM: Healthy utilisation ({pct:.1f}%). Watch trend."
    return f"NORMAL: Within safe range ({pct:.1f}%)."

def rec_throughput(pct):
    if pct is None:
        return "NO METRICS DATA: Diagnostic settings missing in Azure Monitor"
    if pct > 100:
        return f"CRITICAL: Peak throughput exceeds SKU max ({pct:.1f}%). Investigate immediately."
    if pct > THROUGHPUT_HIGH_PCT:
        return f"HIGH: Approaching throughput limit ({pct:.1f}%). Plan capacity review."
    if pct > 60:
        return f"MEDIUM: Healthy utilisation ({pct:.1f}%). Monitor trend."
    return f"NORMAL: Within safe range ({pct:.1f}%)."

def rec_latency(ms):
    if ms is None:
        return "NO METRICS DATA: Diagnostic settings missing in Azure Monitor"
    if ms >= LATENCY_CRITICAL_MS:
        return f"CRITICAL: Very high E2E latency ({ms:.1f}ms). Contact storage account owner immediately."
    if ms >= LATENCY_HIGH_MS:
        return f"HIGH: Elevated latency ({ms:.1f}ms > 100ms). Reach out to owner — confirm if acceptable."
    if ms > LATENCY_BASELINE_MS:
        return f"WARNING: Above 10ms baseline ({ms:.1f}ms). Monitor trend month-over-month."
    return f"NORMAL: Within 10ms baseline ({ms:.1f}ms)."

def rec_capacity(pct, is_premium, kind):
    if not is_premium:
        return "Standard — consumption-based. Monitor used GiB trend via Resource Graph."
    if "BlockBlob" in kind:
        return "Premium BlockBlob — consumption-based. Monitor used GiB trend."
    if pct is None:
        return "INSUFFICIENT DATA — could not determine provisioned quota."
    if pct >= CAPACITY_CRITICAL_PCT:
        return f"CRITICAL: {pct:.1f}% of provisioned capacity used. Expand immediately."
    if pct >= CAPACITY_HIGH_PCT:
        return f"HIGH: {pct:.1f}% used. Plan expansion within 30 days."
    if pct >= 60:
        return f"MEDIUM: {pct:.1f}% used. Monitor trend."
    return f"NORMAL: {pct:.1f}% used. Within safe range."


# ═══════════════════════════════════════════════════════════════════════════
# ▌ HELPER FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════════

def _val(v):
    """Safe .value extractor for Azure SDK enum objects."""
    return v.value if hasattr(v, "value") else (str(v) if v is not None else "")

def _pct(val, cap):
    return round(val / cap * 100, 2) if (val is not None and cap) else None

def _gib(b):
    return round(b / 1024**3, 4) if b is not None else None

def _mbs(bps):
    return round(bps / 1024**2, 4) if bps is not None else None

def _avg(vals):
    return (sum(vals) / len(vals)) if vals else None

def _peak(vals):
    return max(vals) if vals else None


# ═══════════════════════════════════════════════════════════════════════════
# ▌ 1. FETCH CAPACITY DATA (VIA AZ CLI SUBPROCESS)
# ═══════════════════════════════════════════════════════════════════════════

def fetch_capacity_via_cli():
    """Queries Azure Resource Graph using `az graph query` CLI."""
    print("\n[1/4] Fetching Capacity via Azure CLI (az graph query)...")
    
    query = """
    resources
    | where type =~ 'microsoft.storage/storageaccounts'
    | extend used = properties.usedCapacity
    | extend kind = properties.kind
    | extend sku = properties.sku.name
    | project subscriptionId, resourceGroup, name, location, kind, sku, used
    """
    
    try:
        # Run the az cli command using the exact absolute path
        result = subprocess.run(
            [AZ_CLI_PATH, "graph", "query", "-q", query, "--output", "json"],
            capture_output=True,
            text=True,
            check=True,
            encoding="utf-8"
        )
        
        data = json.loads(result.stdout)
        print(f"      Found {len(data)} accounts via CLI.")
        return data
    except subprocess.CalledProcessError as e:
        print(f"      ERROR: CLI execution failed.\nStdErr: {e.stderr}")
        return []
    except json.JSONDecodeError as e:
        print(f"      ERROR: Failed to parse CLI JSON output. {e}")
        return []


# ═══════════════════════════════════════════════════════════════════════════
# ▌ 2. FETCH METRICS DATA (AZURE MONITOR - PERFORMANCE)
# ═══════════════════════════════════════════════════════════════════════════

def _call_metrics(mc, resource_id, metric_name, namespace):
    """Single metrics.list() call."""
    aggregation = METRIC_AGG[metric_name]
    attr = {"count": "count", "total": "total", "average": "average"}[aggregation.lower()]
    result = mc.metrics.list(
        resource_uri=resource_id,
        timespan=f"{START_TIME.isoformat()}/{END_TIME.isoformat()}",
        interval=INTERVAL,
        metricnames=metric_name,
        aggregation=aggregation,
        metricnamespace=namespace,
    )
    values = []
    for m in result.value:
        for ts in m.timeseries:
            for dp in ts.data:
                v = getattr(dp, attr, None)
                if v is not None:
                    values.append(float(v))
    return values

def fetch_monitor_metrics(mc, resource_id, metric_name):
    """Fetch performance metrics with fallback."""
    try:
        return _call_metrics(mc, resource_id, metric_name, NS_ACCOUNT)
    except HttpResponseError as exc:
        code = getattr(exc.error, "code", "") or ""
        if "BadRequest" in code:
            for ns in NS_FALLBACK:
                try:
                    vals = _call_metrics(mc, resource_id, metric_name, ns)
                    if vals:
                        return vals
                except HttpResponseError:
                    continue
            return []
        return []
    except Exception:
        return []


# ═══════════════════════════════════════════════════════════════════════════
# ▌ 3. MERGE AND ENRICH DATA
# ═══════════════════════════════════════════════════════════════════════════

def enrich_premium_capacity(records, credential):
    """Enrich Allocated Capacity for Premium FileStorage via SDK."""
    targets = [
        r for r in records
        if r.get("IsPremium") and "FileStorage" in r.get("Kind", "")
    ]
    if not targets:
        return records
    
    print(f"\n[+] Enriching quota for {len(targets)} premium FileStorage account(s) …")
    for r in targets:
        try:
            sc = StorageManagementClient(credential, r["SubscriptionId"])
            shares = list(sc.file_shares.list(r["ResourceGroup"], r["StorageAccountName"]))
            total_provisioned = sum(s.share_quota or 0 for s in shares)
            total_used_bytes = sum(s.share_usage_bytes or 0 for s in shares)
            if total_provisioned > 0:
                used_gib = round(total_used_bytes / 1024**3, 4) if total_used_bytes else r.get("UsedCapacity_GiB")
                util_pct = _pct(used_gib, total_provisioned)
                r["AllocatedCapacity_GiB"] = round(float(total_provisioned), 4)
                r["UsedCapacity_GiB"] = used_gib
                r["Capacity_Utilisation_Pct"] = util_pct
                r["CapacityNote"] = f"{len(shares)} share(s); from ShareQuota property"
                r["Capacity_Recommendation"] = rec_capacity(util_pct, True, r["Kind"])
            else:
                r["CapacityNote"] = "No file shares found or ShareQuota=0"
                r["Capacity_Recommendation"] = rec_capacity(None, True, r["Kind"])
        except Exception as ex:
            r["CapacityNote"] = f"Could not fetch share data: {ex}"
    return records

def process_account_row(row, credential):
    """Combine ARG capacity with Monitor Metrics for a single account."""
    sub_id = row["subscriptionId"]
    name = row["name"]
    rg = row["resourceGroup"]
    location = row.get("location", "")
    kind = row.get("kind", "StorageV2")
    sku_name = row.get("sku", "Standard_LRS")
    is_premium = "Premium" in sku_name
    resource_id = f"/subscriptions/{sub_id}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{name}"

    # ARG Capacity
    used_capacity_gib = _gib(row.get("used"))

    # SKU Limits
    iops_limit, tp_mbps_limit = SKU_LIMITS.get(sku_name, (DEFAULT_IOPS_LIMIT, DEFAULT_THROUGHPUT_MBPS))
    tp_limit_bps = tp_mbps_limit * 1024 * 1024

    try:
        mc = MonitorManagementClient(credential, sub_id)

        # ── IOPS ─────────────────────────────────────────────────────────
        tx_vals = fetch_monitor_metrics(mc, resource_id, "Transactions")
        peak_iops = _peak([v / 3600 for v in tx_vals]) if tx_vals else None
        iops_util = _pct(peak_iops, iops_limit)

        # ── Latency ──────────────────────────────────────────────────────
        e2e_vals = fetch_monitor_metrics(mc, resource_id, "SuccessE2ELatency")
        srv_vals = fetch_monitor_metrics(mc, resource_id, "SuccessServerLatency")
        avg_e2e = _avg(e2e_vals)
        avg_srv = _avg(srv_vals)

        # ── Throughput ───────────────────────────────────────────────────
        in_vals = fetch_monitor_metrics(mc, resource_id, "Ingress")
        out_vals = fetch_monitor_metrics(mc, resource_id, "Egress")
        peak_tp_bps = ((_peak(in_vals) or 0) + (_peak(out_vals) or 0)) / 3600
        tp_util = _pct(peak_tp_bps, tp_limit_bps)

        data_status = "OK"

    except Exception as e:
        data_status = f"PERMISSION_ERROR:{e}"
        peak_iops = iops_util = avg_e2e = avg_srv = peak_tp_bps = tp_util = None

    return {
        "SubscriptionId": sub_id,
        "SubscriptionName": "UNKNOWN", # Filled in Main
        "ResourceGroup": rg,
        "StorageAccountName": name,
        "Location": location,
        "SKU": sku_name,
        "Kind": kind,
        "IsPremium": is_premium,
        "DataStatus": data_status,
        # Capacity from ARG + quota enrich later
        "UsedCapacity_GiB": used_capacity_gib,
        "AllocatedCapacity_GiB": None,
        "Capacity_Utilisation_Pct": None,
        "CapacityNote": "Fetched via Azure Resource Graph",
        "Capacity_Recommendation": rec_capacity(None, is_premium, kind),
        # IOPS
        "PeakIOPS_PerSec": peak_iops,
        "EstimatedIOPS_Limit": iops_limit,
        "IOPS_Utilisation_Pct": iops_util,
        "IOPS_Critical_Flag": bool(iops_util and iops_util > IOPS_CRITICAL_PCT),
        "IOPS_Recommendation": rec_iops(iops_util, name),
        # Latency
        "AvgE2ELatency_ms": avg_e2e,
        "AvgServerLatency_ms": avg_srv,
        "Latency_Baseline_ms": LATENCY_BASELINE_MS,
        "Latency_WarningFlag": bool(avg_e2e and avg_e2e > LATENCY_BASELINE_MS),
        "Latency_HighFlag": bool(avg_e2e and avg_e2e > LATENCY_HIGH_MS),
        "Latency_CriticalFlag": bool(avg_e2e and avg_e2e > LATENCY_CRITICAL_MS),
        "Latency_Recommendation": rec_latency(avg_e2e),
        # Throughput
        "PeakThroughput_MBps": _mbs(peak_tp_bps),
        "MaxThroughput_Limit_MBps": tp_mbps_limit,
        "PeakIngress_MBps": _mbs((_peak(in_vals) or 0) / 3600),
        "PeakEgress_MBps": _mbs((_peak(out_vals) or 0) / 3600),
        "Throughput_Utilisation_Pct": tp_util,
        "Throughput_Recommendation": rec_throughput(tp_util),
    }


# ═══════════════════════════════════════════════════════════════════════════
# ▌ 4. OUTPUT WRITERS
# ═══════════════════════════════════════════════════════════════════════════

BASE_COLS = [
    "SubscriptionName", "ResourceGroup", "StorageAccountName", "Location",
    "SKU", "Kind", "IsPremium", "DataStatus"
]
SHEET_COLS = {
    "iops": BASE_COLS + [
        "PeakIOPS_PerSec", "EstimatedIOPS_Limit", "IOPS_Utilisation_Pct",
        "IOPS_Critical_Flag", "IOPS_Recommendation"
    ],
    "latency": BASE_COLS + [
        "AvgE2ELatency_ms", "AvgServerLatency_ms", "Latency_Baseline_ms",
        "Latency_WarningFlag", "Latency_HighFlag", "Latency_CriticalFlag",
        "Latency_Recommendation"
    ],
    "throughput": BASE_COLS + [
        "PeakThroughput_MBps", "MaxThroughput_Limit_MBps",
        "PeakIngress_MBps", "PeakEgress_MBps",
        "Throughput_Utilisation_Pct", "Throughput_Recommendation"
    ],
    "capacity": BASE_COLS + [
        "UsedCapacity_GiB", "AllocatedCapacity_GiB",
        "Capacity_Utilisation_Pct", "CapacityNote", "Capacity_Recommendation"
    ],
}
SORT_KEY = {
    "iops": "IOPS_Utilisation_Pct",
    "latency": "AvgE2ELatency_ms",
    "throughput": "Throughput_Utilisation_Pct",
    "capacity": "Capacity_Utilisation_Pct",
}

def build_sheet(df, sheet):
    cols = [c for c in SHEET_COLS[sheet] if c in df.columns]
    result = df[cols].copy()
    sk = SORT_KEY[sheet]
    if sk in result.columns:
        result = result.sort_values(sk, ascending=False, na_position="last")
    return result.reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════════════════
# ▌ 5. MAIN EXECUTION
# ═══════════════════════════════════════════════════════════════════════════

def main():
    print("=" * 72)
    print("  Azure Storage Hybrid Report")
    print("  - Capacity: Azure Resource Graph CLI (Fixed Exact Path)")
    print("  - IOPS/Throughput: Azure Monitor (Requires Diagnostics)")
    print(f"  - Period  : {START_TIME.date()} → {END_TIME.date()}  (30 days)")
    print("=" * 72)

    credential = DefaultAzureCredential()
    
    # 1. Fetch Subscription Names
    print("\n[1/3] Discovering subscriptions …")
    sub_client = SubscriptionClient(credential)
    subs = {s.subscription_id: s.display_name for s in sub_client.subscriptions.list() if s.state == "Enabled"}
    print(f"      {len(subs)} active subscriptions found.")

    # 2. Fetch Capacity Data (ARG via Subprocess CLI)
    raw_capacity = fetch_capacity_via_cli()
    if not raw_capacity:
        print("Exiting: No capacity data returned from Resource Graph.")
        sys.exit(1)

    # 3. Map Subscription Names
    for row in raw_capacity:
        row["subscriptionName"] = subs.get(row["subscriptionId"], row["subscriptionId"])

    print(f"\n[2/3] Fetching performance metrics ({MAX_WORKERS} threads) …\n")
    records = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(process_account_row, row, credential): row for row in raw_capacity}
        with tqdm(total=len(futures), unit="acct", ncols=80) as bar:
            for fut in as_completed(futures):
                try:
                    records.append(fut.result())
                except Exception as e:
                    row = futures[fut]
                    log.warning("Worker failed for %s: %s", row["name"], e)
                    records.append({
                        "StorageAccountName": row["name"],
                        "SubscriptionId": row["subscriptionId"],
                        "DataStatus": f"WORKER_ERROR:{e}",
                    })
                bar.update(1)

    # 4. Enrich Premium File Quotas
    records = enrich_premium_capacity(records, credential)

    # 5. Write Outputs
    print("\n[3/3] Writing output …")
    df = pd.DataFrame(records)
    sheets = {n: build_sheet(df, n) for n in ("iops", "latency", "throughput", "capacity")}

    for sname, sdf in sheets.items():
        path = OUTPUT_DIR / f"azure_storage_{sname}.csv"
        sdf.to_csv(path, index=False)
        sk = SORT_KEY[sname]
        n_data = sdf[sk].notna().sum() if sk in sdf.columns else 0
        print(f"      ✓  {path.name:44}  {len(sdf):>4} rows  ({n_data} with data)")

    # JSON
    jp = OUTPUT_DIR / "azure_storage_report.json"
    payload = {
        "metadata": {
            "generated_utc": END_TIME.strftime("%Y-%m-%dT%H:%M:%SZ"),
            "method": "Hybrid (CLI + Monitor)",
            "total_accounts": len(records),
        },
        "top20_iops": json.loads(sheets["iops"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_latency": json.loads(sheets["latency"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_throughput": json.loads(sheets["throughput"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_capacity": json.loads(sheets["capacity"].head(TOP_N).to_json(orient="records", default_handler=str)),
    }
    jp.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    print(f"      ✓  azure_storage_report.json                ({len(records)} accounts)")

    print("\n" + "=" * 72)
    print("  SUMMARY")
    print("=" * 72)
    print(f"  Total Accounts       : {len(records)}")
    print(f"  With Capacity Data   : {df['UsedCapacity_GiB'].notna().sum()}")
    print(f"  With IOPS Data       : {df['IOPS_Utilisation_Pct'].notna().sum()}")
    print(f"  With Latency Data    : {df['AvgE2ELatency_ms'].notna().sum()}")
    print(f"  Missing Diagnostics  : {len(records) - df['IOPS_Utilisation_Pct'].notna().sum()}")
    print("=" * 72)

if __name__ == "__main__":
    main()