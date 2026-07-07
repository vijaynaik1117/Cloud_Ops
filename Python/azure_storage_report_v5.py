#!/usr/bin/env python3
"""
azure_storage_report_v5.py
==========================
Fixes all issues found across v2 → v4.

Version history
───────────────
  v2  : Initial build — zero data. Missing metricnamespace, wrong aggregation
        type for Transactions ("Total" instead of "Count"), Kind enum repr.
  v3  : Fixed aggregation types and enum repr — still zero data.
        metricnamespace still missing.
  v4  : Added metricnamespace="Microsoft.Storage/storageAccounts" — namespace
        fix worked (API now processes requests). 14 accounts raised BadRequest.
        945 accounts returned data (seen in 08:36 run, images uploaded).
  v5  : Fixes the 14 BadRequest accounts.
        Root cause: UsedCapacity metric for certain account kinds (BlobStorage,
        Function-App storage, mixed-service accounts) must use the sub-service
        namespace "Microsoft.Storage/storageAccounts/blobServices", not the
        account-level namespace. Fix: try account-level first; on BadRequest,
        retry each sub-service namespace and take the first that succeeds.

        Also adds PremiumV2_LRS / StandardV2_LRS to SKU_LIMITS (new Azure SKUs
        missing from previous versions that caused incorrect limit lookups).

Auth     : Azure CLI — `az login` — Contributor at mg-shve is sufficient.
Window   : Last 30 days, PT1H intervals
Workers  : 10 parallel threads (keep ≤10 for CLI token stability)

Output files (written alongside this script)
────────────────────────────────────────────
  azure_storage_iops.csv
  azure_storage_latency.csv
  azure_storage_throughput.csv
  azure_storage_capacity.csv
  azure_storage_permission_issues.csv
  azure_storage_report.json

Requirements
────────────
  pip install azure-identity azure-mgmt-storage azure-mgmt-monitor \
              azure-mgmt-subscription pandas tqdm
"""

import json
import sys
import time
import warnings
import logging
from datetime import datetime, timezone, timedelta
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from threading import Lock

import pandas as pd
from tqdm import tqdm

from azure.identity import AzureCliCredential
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
# ▌ THREAD-SAFE CREDENTIAL WRAPPER
# ═══════════════════════════════════════════════════════════════════════════

class CachedTokenCredential:
    """Serialises az-CLI token calls so threads don't race on the cache."""
    def __init__(self, cli_cred):
        self._cli   = cli_cred
        self._cache = {}
        self._lock  = Lock()

    def _get(self, *scopes):
        key = " ".join(scopes)
        with self._lock:
            tok = self._cache.get(key)
            if tok is None or tok.expires_on < (time.time() + 300):
                tok = self._cli.get_token(*scopes)
                self._cache[key] = tok
        return tok

    def get_token(self, *scopes, **_kw):      return self._get(*scopes)
    def get_token_info(self, *scopes, **_kw): return self._get(*scopes)


# ═══════════════════════════════════════════════════════════════════════════
# ▌ CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════════

END_TIME    = datetime.now(timezone.utc)
START_TIME  = END_TIME - timedelta(days=30)
INTERVAL    = "PT1H"
MAX_WORKERS = 10
TOP_N       = 20
OUTPUT_DIR  = Path(__file__).parent

# ── Metric namespaces ────────────────────────────────────────────────────
# Account-level: Transactions, Ingress, Egress, Latency
NS_ACCOUNT  = "Microsoft.Storage/storageAccounts"
# Sub-service namespaces tried as fallback for UsedCapacity on BadRequest
NS_FALLBACK_CAPACITY = [
    "Microsoft.Storage/storageAccounts/blobServices",
    "Microsoft.Storage/storageAccounts/fileServices",
    "Microsoft.Storage/storageAccounts/tableServices",
    "Microsoft.Storage/storageAccounts/queueServices",
]

# ── SKU performance limits: (max_iops, max_throughput_MBps) ─────────────
# Source: https://learn.microsoft.com/azure/storage/common/scalability-targets-standard-account
SKU_LIMITS = {
    "Premium_LRS":     (20_000,  200),
    "Premium_ZRS":     (20_000,  200),
    "PremiumV2_LRS":   (80_000, 1_200),   # new SKU — added in v5
    "PremiumV2_ZRS":   (80_000, 1_200),   # new SKU — added in v5
    "Standard_LRS":    (20_000,   60),
    "Standard_GRS":    (20_000,   60),
    "Standard_RAGRS":  (20_000,   60),
    "Standard_ZRS":    (20_000,   60),
    "Standard_GZRS":   (20_000,   60),
    "Standard_RAGZRS": (20_000,   60),
    "StandardV2_LRS":  (20_000,   60),    # new SKU — added in v5
    "StandardV2_GRS":  (20_000,   60),    # new SKU — added in v5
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
# Transactions = Count  (ops, NOT bytes)
# Ingress/Egress = Total  (bytes per interval)
# Latency = Average  (milliseconds)
# UsedCapacity = Average  (bytes)
METRIC_AGG = {
    "Transactions":         "Count",
    "Ingress":              "Total",
    "Egress":               "Total",
    "SuccessE2ELatency":    "Average",
    "SuccessServerLatency": "Average",
    "UsedCapacity":         "Average",
}

# SDK MetricValue attribute per aggregation name
_AGG_ATTR = {
    "count":   "count",
    "total":   "total",
    "average": "average",
    "maximum": "maximum",
    "minimum": "minimum",
}


# ═══════════════════════════════════════════════════════════════════════════
# ▌ RECOMMENDATION GENERATORS
# ═══════════════════════════════════════════════════════════════════════════

def rec_iops(pct, name):
    if pct is None:           return "INSUFFICIENT DATA — account may be idle or metric unavailable"
    if pct > IOPS_CRITICAL_PCT:   return f"CRITICAL: Peak IOPS exceeds limit ({pct:.1f}%). Upgrade SKU or shard load for {name}."
    if pct > IOPS_HIGH_PCT:       return f"HIGH: Approaching IOPS limit ({pct:.1f}%). Schedule capacity review."
    if pct > 60:                  return f"MEDIUM: Healthy utilisation ({pct:.1f}%). Watch trend."
    return                        f"NORMAL: Within safe range ({pct:.1f}%)."

def rec_throughput(pct):
    if pct is None:               return "INSUFFICIENT DATA — account may be idle or metric unavailable"
    if pct > 100:                 return f"CRITICAL: Peak throughput exceeds SKU max ({pct:.1f}%). Investigate immediately."
    if pct > THROUGHPUT_HIGH_PCT: return f"HIGH: Approaching throughput limit ({pct:.1f}%). Plan capacity review."
    if pct > 60:                  return f"MEDIUM: Healthy utilisation ({pct:.1f}%). Monitor trend."
    return                        f"NORMAL: Within safe range ({pct:.1f}%)."

def rec_latency(ms):
    if ms is None:                return "INSUFFICIENT DATA — account may be idle (no transactions in period)"
    if ms >= LATENCY_CRITICAL_MS: return f"CRITICAL: Very high E2E latency ({ms:.1f}ms). Contact storage account owner immediately."
    if ms >= LATENCY_HIGH_MS:     return f"HIGH: Elevated latency ({ms:.1f}ms > 100ms). Reach out to owner — confirm if acceptable."
    if ms > LATENCY_BASELINE_MS:  return f"WARNING: Above 10ms baseline ({ms:.1f}ms). Monitor trend month-over-month."
    return                        f"NORMAL: Within 10ms baseline ({ms:.1f}ms)."

def rec_capacity(pct, is_premium, kind):
    if not is_premium:            return "Standard — consumption-based, no fixed allocation. Monitor used GiB trend."
    if "BlockBlob" in kind:       return "Premium BlockBlob — consumption-based. Monitor used GiB trend."
    if pct is None:               return "INSUFFICIENT DATA — could not determine provisioned quota."
    if pct >= CAPACITY_CRITICAL_PCT: return f"CRITICAL: {pct:.1f}% of provisioned capacity used. Expand immediately."
    if pct >= CAPACITY_HIGH_PCT:     return f"HIGH: {pct:.1f}% used. Plan expansion within 30 days."
    if pct >= 60:                    return f"MEDIUM: {pct:.1f}% used. Monitor trend."
    return                           f"NORMAL: {pct:.1f}% used. Within safe range."


# ═══════════════════════════════════════════════════════════════════════════
# ▌ METRIC FETCH
# ═══════════════════════════════════════════════════════════════════════════

def _call_metrics(mc, resource_id, metric_name, namespace):
    """Single metrics.list() call. Returns list of float values or raises."""
    aggregation = METRIC_AGG[metric_name]
    attr        = _AGG_ATTR[aggregation.lower()]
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


def fetch_metric(mc, resource_id, metric_name):
    """
    Fetch metric values with namespace fallback for BadRequest.

    Strategy:
      1. Try account-level namespace (NS_ACCOUNT) — works for most metrics
         on most account types.
      2. If BadRequest and metric is UsedCapacity, try each sub-service
         namespace (blob/file/table/queue) and return the first non-empty result.
         This fixes the 14 BadRequest accounts seen in v4 (Function-App storage,
         mixed-service accounts where capacity lives at the sub-service level).
    """
    try:
        return _call_metrics(mc, resource_id, metric_name, NS_ACCOUNT)

    except HttpResponseError as exc:
        code = getattr(exc.error, "code", "") or ""

        # Only attempt fallback for BadRequest on UsedCapacity
        if "BadRequest" in code and metric_name == "UsedCapacity":
            for ns in NS_FALLBACK_CAPACITY:
                try:
                    vals = _call_metrics(mc, resource_id, metric_name, ns)
                    if vals:
                        return vals
                except HttpResponseError:
                    continue
            return []   # all sub-service namespaces exhausted

        # For other metrics / other error codes — log and return empty
        acct = resource_id.split("/")[-1]
        log.warning("Metric fetch failed [%s] %s: %s", metric_name, acct, code)
        return []

    except Exception as exc:
        acct = resource_id.split("/")[-1]
        log.warning("Unexpected error [%s] %s: %s", metric_name, acct, exc)
        return []


def _peak(mc, rid, metric):
    vals = fetch_metric(mc, rid, metric)
    return max(vals) if vals else None

def _avg(mc, rid, metric):
    vals = fetch_metric(mc, rid, metric)
    return (sum(vals) / len(vals)) if vals else None

def _pct(val, cap):
    return round(val / cap * 100, 2) if (val is not None and cap) else None

def _gib(b):
    return round(b / 1024**3, 4) if b is not None else None

def _mbs(bps):
    return round(bps / 1024**2, 4) if bps is not None else None

def _val(v):
    """Safe .value extractor for Azure SDK enum objects."""
    return v.value if hasattr(v, "value") else (str(v) if v is not None else "")


# ═══════════════════════════════════════════════════════════════════════════
# ▌ PER-ACCOUNT WORKER  (runs in ThreadPoolExecutor)
# ═══════════════════════════════════════════════════════════════════════════

def process_account(args):
    credential, sub_id, sub_name, acct = args

    name        = acct.name
    rg          = acct.id.split("/")[4]
    location    = acct.location or ""
    kind        = _val(acct.kind)   or "StorageV2"
    sku_raw     = acct.sku.name if acct.sku else None
    sku_name    = _val(sku_raw) or "Standard_LRS"
    is_premium  = "Premium" in sku_name
    resource_id = acct.id

    iops_limit, tp_mbps_limit = SKU_LIMITS.get(sku_name, (DEFAULT_IOPS_LIMIT, DEFAULT_THROUGHPUT_MBPS))
    tp_limit_bps = tp_mbps_limit * 1024 * 1024

    base = {
        "SubscriptionId":     sub_id,
        "SubscriptionName":   sub_name,
        "ResourceGroup":      rg,
        "StorageAccountName": name,
        "Location":           location,
        "SKU":                sku_name,
        "Kind":               kind,
        "IsPremium":          is_premium,
        "ReportWindowDays":   30,
        "ReportGeneratedUTC": END_TIME.strftime("%Y-%m-%dT%H:%M:%SZ"),
    }

    try:
        mc = MonitorManagementClient(credential, sub_id)

        # ── IOPS ─────────────────────────────────────────────────────────
        # Transactions = Count type. Peak hourly count ÷ 3600 = peak ops/sec.
        peak_tx   = _peak(mc, resource_id, "Transactions")
        peak_iops = round(peak_tx / 3600, 4) if peak_tx else None
        iops_util = _pct(peak_iops, iops_limit)

        # ── Latency (ms) ─────────────────────────────────────────────────
        avg_e2e   = _avg(mc, resource_id, "SuccessE2ELatency")
        avg_srv   = _avg(mc, resource_id, "SuccessServerLatency")
        avg_e2e   = round(avg_e2e, 4) if avg_e2e else None
        avg_srv   = round(avg_srv, 4) if avg_srv else None

        # ── Throughput ───────────────────────────────────────────────────
        # Peak hourly bytes ÷ 3600 = peak bytes/sec → compare vs SKU max.
        peak_in_hr  = _peak(mc, resource_id, "Ingress") or None
        peak_out_hr = _peak(mc, resource_id, "Egress")  or None
        peak_tp_bps = ((peak_in_hr or 0) + (peak_out_hr or 0)) / 3600 \
                      if (peak_in_hr or peak_out_hr) else None
        tp_util     = _pct(peak_tp_bps, tp_limit_bps)

        # ── Capacity ─────────────────────────────────────────────────────
        # fetch_metric handles BadRequest by trying sub-service namespaces.
        avg_used    = _avg(mc, resource_id, "UsedCapacity")

        data_status = "OK"

    except HttpResponseError as exc:
        code = getattr(exc.error, "code", "Unknown")
        log.warning("Permission error %s/%s: %s", sub_name, name, code)
        return {
            **base, "DataStatus": f"PERMISSION_ERROR:{code}",
            "PeakIOPS_PerSec": None, "EstimatedIOPS_Limit": iops_limit,
            "IOPS_Utilisation_Pct": None, "IOPS_Critical_Flag": False,
            "IOPS_Recommendation": rec_iops(None, name),
            "AvgE2ELatency_ms": None, "AvgServerLatency_ms": None,
            "Latency_Baseline_ms": LATENCY_BASELINE_MS,
            "Latency_WarningFlag": False, "Latency_HighFlag": False, "Latency_CriticalFlag": False,
            "Latency_Recommendation": rec_latency(None),
            "PeakThroughput_MBps": None, "MaxThroughput_Limit_MBps": tp_mbps_limit,
            "PeakIngress_MBps": None, "PeakEgress_MBps": None,
            "Throughput_Utilisation_Pct": None, "Throughput_Recommendation": rec_throughput(None),
            "UsedCapacity_GiB": None, "AllocatedCapacity_GiB": None,
            "Capacity_Utilisation_Pct": None, "CapacityNote": f"Permission error: {code}",
            "Capacity_Recommendation": rec_capacity(None, is_premium, kind),
        }

    return {
        **base, "DataStatus": data_status,
        # IOPS
        "PeakIOPS_PerSec":            peak_iops,
        "EstimatedIOPS_Limit":        iops_limit,
        "IOPS_Utilisation_Pct":       iops_util,
        "IOPS_Critical_Flag":         bool(iops_util and iops_util > IOPS_CRITICAL_PCT),
        "IOPS_Recommendation":        rec_iops(iops_util, name),
        # Latency
        "AvgE2ELatency_ms":           avg_e2e,
        "AvgServerLatency_ms":        avg_srv,
        "Latency_Baseline_ms":        LATENCY_BASELINE_MS,
        "Latency_WarningFlag":        bool(avg_e2e and avg_e2e > LATENCY_BASELINE_MS),
        "Latency_HighFlag":           bool(avg_e2e and avg_e2e > LATENCY_HIGH_MS),
        "Latency_CriticalFlag":       bool(avg_e2e and avg_e2e > LATENCY_CRITICAL_MS),
        "Latency_Recommendation":     rec_latency(avg_e2e),
        # Throughput
        "PeakThroughput_MBps":        _mbs(peak_tp_bps),
        "MaxThroughput_Limit_MBps":   tp_mbps_limit,
        "PeakIngress_MBps":           _mbs((peak_in_hr or 0) / 3600),
        "PeakEgress_MBps":            _mbs((peak_out_hr or 0) / 3600),
        "Throughput_Utilisation_Pct": tp_util,
        "Throughput_Recommendation":  rec_throughput(tp_util),
        # Capacity (AllocatedCapacity enriched later for premium FileStorage)
        "UsedCapacity_GiB":           _gib(avg_used),
        "AllocatedCapacity_GiB":      None,
        "Capacity_Utilisation_Pct":   None,
        "CapacityNote":               "",
        "Capacity_Recommendation":    rec_capacity(None, is_premium, kind),
    }


# ═══════════════════════════════════════════════════════════════════════════
# ▌ CAPACITY ENRICHMENT — premium FileStorage (fixes 83.3% uniform bug)
# ═══════════════════════════════════════════════════════════════════════════

def enrich_capacity(records, credential):
    targets = [
        r for r in records
        if r.get("IsPremium") and "FileStorage" in r.get("Kind", "")
        and r.get("DataStatus") == "OK"
    ]
    if not targets:
        return records
    print(f"\n[+] Enriching capacity for {len(targets)} premium FileStorage account(s) …")
    for r in targets:
        try:
            sc     = StorageManagementClient(credential, r["SubscriptionId"])
            shares = list(sc.file_shares.list(r["ResourceGroup"], r["StorageAccountName"]))
            total_provisioned = sum(s.share_quota or 0 for s in shares)
            total_used_bytes  = sum(s.share_usage_bytes or 0 for s in shares)
            if total_provisioned > 0:
                used_gib = round(total_used_bytes / 1024**3, 4) if total_used_bytes else r.get("UsedCapacity_GiB")
                util_pct = _pct(used_gib, total_provisioned)
                r["AllocatedCapacity_GiB"]    = round(float(total_provisioned), 4)
                r["UsedCapacity_GiB"]         = used_gib
                r["Capacity_Utilisation_Pct"] = util_pct
                r["CapacityNote"]             = f"{len(shares)} share(s); from ShareQuota property"
                r["Capacity_Recommendation"]  = rec_capacity(util_pct, True, r["Kind"])
            else:
                r["CapacityNote"] = "No file shares found or ShareQuota=0"
        except Exception as ex:
            r["CapacityNote"] = f"Could not fetch share data: {ex}"
    return records


# ═══════════════════════════════════════════════════════════════════════════
# ▌ OUTPUT
# ═══════════════════════════════════════════════════════════════════════════

BASE_COLS = [
    "SubscriptionName", "ResourceGroup", "StorageAccountName",
    "Location", "SKU", "Kind", "IsPremium", "DataStatus",
]
SHEET_COLS = {
    "iops": BASE_COLS + [
        "PeakIOPS_PerSec", "EstimatedIOPS_Limit", "IOPS_Utilisation_Pct",
        "IOPS_Critical_Flag", "IOPS_Recommendation",
    ],
    "latency": BASE_COLS + [
        "AvgE2ELatency_ms", "AvgServerLatency_ms", "Latency_Baseline_ms",
        "Latency_WarningFlag", "Latency_HighFlag", "Latency_CriticalFlag",
        "Latency_Recommendation",
    ],
    "throughput": BASE_COLS + [
        "PeakThroughput_MBps", "MaxThroughput_Limit_MBps",
        "PeakIngress_MBps", "PeakEgress_MBps",
        "Throughput_Utilisation_Pct", "Throughput_Recommendation",
    ],
    "capacity": BASE_COLS + [
        "UsedCapacity_GiB", "AllocatedCapacity_GiB",
        "Capacity_Utilisation_Pct", "CapacityNote", "Capacity_Recommendation",
    ],
}
SORT_KEY = {
    "iops":       "IOPS_Utilisation_Pct",
    "latency":    "AvgE2ELatency_ms",
    "throughput": "Throughput_Utilisation_Pct",
    "capacity":   "Capacity_Utilisation_Pct",
}


def build_sheet(df, sheet):
    cols   = [c for c in SHEET_COLS[sheet] if c in df.columns]
    result = df[cols].copy()
    sk     = SORT_KEY[sheet]
    if sk in result.columns:
        result = result.sort_values(sk, ascending=False, na_position="last")
    return result.reset_index(drop=True)


# ═══════════════════════════════════════════════════════════════════════════
# ▌ MAIN
# ═══════════════════════════════════════════════════════════════════════════

def main():
    print("=" * 72)
    print("  Azure Storage Report  v5")
    print(f"  Period  : {START_TIME.date()} → {END_TIME.date()}  (30 days, PT1H)")
    print(f"  Workers : {MAX_WORKERS} parallel threads")
    print(f"  NS      : {NS_ACCOUNT}  (+sub-service fallback for UsedCapacity)")
    print("=" * 72)

    credential = CachedTokenCredential(AzureCliCredential())
    sub_client = SubscriptionClient(credential)

    print("\n[1/4] Discovering subscriptions …")
    subscriptions = list(sub_client.subscriptions.list())
    if not subscriptions:
        print("No subscriptions found — run `az login` and retry.")
        sys.exit(1)
    print(f"      {len(subscriptions)} subscription(s) found.")

    print("\n[2/4] Listing storage accounts …")
    work_items   = []
    skipped_subs = []
    for sub in subscriptions:
        sub_id, sub_name = sub.subscription_id, sub.display_name
        try:
            sc       = StorageManagementClient(credential, sub_id)
            accounts = list(sc.storage_accounts.list())
            work_items.extend((credential, sub_id, sub_name, a) for a in accounts)
            print(f"      {sub_name[:65]:<65}  {len(accounts):>4}")
        except HttpResponseError as exc:
            code = getattr(exc.error, "code", "PermissionError")
            skipped_subs.append({
                "SubscriptionName": sub_name, "SubscriptionId": sub_id,
                "ErrorCode": code,
                "Recommendation": "Grant Reader role to the CLI identity",
            })
            print(f"      {sub_name[:65]:<65}  ⚠ SKIPPED ({code})")

    print(f"\n      Total: {len(work_items)} accounts to process")
    if not work_items:
        print("Nothing to process."); sys.exit(0)

    print(f"\n[3/4] Fetching metrics ({MAX_WORKERS} threads) …\n")
    records = []
    with ThreadPoolExecutor(max_workers=MAX_WORKERS) as pool:
        futures = {pool.submit(process_account, item): item for item in work_items}
        with tqdm(total=len(futures), unit="acct", ncols=80) as bar:
            for fut in as_completed(futures):
                try:
                    records.append(fut.result())
                except Exception as ex:
                    item = futures[fut]
                    log.warning("Worker failed for %s: %s", item[3].name, ex)
                    records.append({
                        "StorageAccountName": item[3].name,
                        "SubscriptionName":   item[2],
                        "DataStatus":         f"WORKER_ERROR:{ex}",
                    })
                bar.update(1)

    records = enrich_capacity(records, credential)

    print("\n[4/4] Writing output …")
    df = pd.DataFrame(records)
    sheets = {n: build_sheet(df, n) for n in ("iops", "latency", "throughput", "capacity")}

    for sname, sdf in sheets.items():
        path = OUTPUT_DIR / f"azure_storage_{sname}.csv"
        sdf.to_csv(path, index=False)
        sk   = SORT_KEY[sname]
        n_data = sdf[sk].notna().sum() if sk in sdf.columns else 0
        print(f"      ✓  {path.name:44}  {len(sdf):>4} rows  ({n_data} with data)")

    if skipped_subs:
        pp = OUTPUT_DIR / "azure_storage_permission_issues.csv"
        pd.DataFrame(skipped_subs).to_csv(pp, index=False)
        print(f"      ✓  azure_storage_permission_issues.csv   ({len(skipped_subs)} sub(s))")

    # JSON
    payload = {
        "metadata": {
            "generated_utc":            END_TIME.strftime("%Y-%m-%dT%H:%M:%SZ"),
            "version":                  "v5",
            "window_days":              30,
            "metric_interval":          INTERVAL,
            "metric_namespace":         NS_ACCOUNT,
            "total_accounts_processed": len(records),
            "subscriptions_ok": [
                s.display_name for s in subscriptions
                if s.subscription_id not in {x["SubscriptionId"] for x in skipped_subs}
            ],
            "subscriptions_skipped": skipped_subs,
            "thresholds": {
                "iops_critical_pct":    IOPS_CRITICAL_PCT,
                "iops_high_pct":        IOPS_HIGH_PCT,
                "latency_baseline_ms":  LATENCY_BASELINE_MS,
                "latency_high_ms":      LATENCY_HIGH_MS,
                "latency_critical_ms":  LATENCY_CRITICAL_MS,
                "throughput_high_pct":  THROUGHPUT_HIGH_PCT,
                "capacity_critical_pct":CAPACITY_CRITICAL_PCT,
                "capacity_high_pct":    CAPACITY_HIGH_PCT,
            },
            "calc_notes": {
                "iops":       "Peak IOPS = max hourly Transactions (Count) ÷ 3600",
                "throughput": "Peak MBps = max hourly (Ingress+Egress Total) ÷ 3600 ÷ 1048576",
                "latency":    "Avg E2E latency = mean of hourly Average values over 30 days",
                "capacity":   "UsedCapacity: account-level namespace first; sub-service fallback on BadRequest",
            },
        },
        "top20_iops":       json.loads(sheets["iops"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_latency":    json.loads(sheets["latency"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_throughput": json.loads(sheets["throughput"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "top20_capacity":   json.loads(sheets["capacity"].head(TOP_N).to_json(orient="records", default_handler=str)),
        "all_accounts":     json.loads(df.to_json(orient="records", default_handler=str)),
    }
    jp = OUTPUT_DIR / "azure_storage_report.json"
    jp.write_text(json.dumps(payload, indent=2), encoding="utf-8")
    print(f"      ✓  azure_storage_report.json                ({len(records)} accounts)")

    # Summary
    def _n(col):
        return df[col].notna().sum() if col in df.columns else 0
    def _b(col):
        return int(df[col].sum()) if col in df.columns else 0

    n_iops  = _n("IOPS_Utilisation_Pct")
    n_lat   = _n("AvgE2ELatency_ms")
    n_tp    = _n("Throughput_Utilisation_Pct")
    n_cap   = _n("UsedCapacity_GiB")
    n_crit  = _b("IOPS_Critical_Flag")
    n_lhigh = _b("Latency_HighFlag")
    n_perm  = int(df.get("DataStatus", pd.Series(dtype=str)).str.startswith("PERMISSION").sum())
    n_idle  = int(
        (df.get("DataStatus", pd.Series(dtype=str)) == "OK") &
        df.get("IOPS_Utilisation_Pct", pd.Series(dtype=float)).isna()
    ) if "DataStatus" in df.columns else 0

    print("\n" + "=" * 72)
    print("  DATA COVERAGE")
    print("=" * 72)
    print(f"  Total accounts        : {len(records)}")
    print(f"  With IOPS data        : {n_iops}")
    print(f"  With Latency data     : {n_lat}")
    print(f"  With Throughput data  : {n_tp}")
    print(f"  With Capacity data    : {n_cap}")
    print(f"  Permission errors     : {n_perm}")
    print(f"  Idle (no transactions): {len(records) - n_iops - n_perm}")

    print("\n" + "=" * 72)
    print("  ALERT FLAGS")
    print("=" * 72)
    print(f"  🔴 IOPS critical (>100%)          : {n_crit}")
    print(f"  🟡 Latency high  (>{LATENCY_HIGH_MS}ms)          : {n_lhigh}")

    if n_iops > 0:
        print(f"\n  TOP {TOP_N} — IOPS UTILISATION")
        print("  " + "-" * 68)
        cols = ["StorageAccountName", "SubscriptionName", "IOPS_Utilisation_Pct", "IOPS_Critical_Flag"]
        print(sheets["iops"][[c for c in cols if c in sheets["iops"].columns]].head(TOP_N).to_string(index=False))

    if n_lat > 0:
        print(f"\n  TOP {TOP_N} — E2E LATENCY (ms)")
        print("  " + "-" * 68)
        cols = ["StorageAccountName", "SubscriptionName", "AvgE2ELatency_ms", "Latency_HighFlag"]
        print(sheets["latency"][[c for c in cols if c in sheets["latency"].columns]].head(TOP_N).to_string(index=False))

    print(f"\n  Next report due: 10–13 July 2026  |  Review call: 15 July 2026")
    print("=" * 72)


if __name__ == "__main__":
    main()
