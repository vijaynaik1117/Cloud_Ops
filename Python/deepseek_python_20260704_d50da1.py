#!/usr/bin/env python3
"""
azure_storage_parallel_working.py
=================================
Merged version - Parallel processing with working metrics collection.
Combines v5's threading with deepseek's reliable metric fetching.
"""

import os
import sys
import json
import warnings
import logging
import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone, timedelta
from pathlib import Path
from threading import Lock
from typing import Optional, Dict, List, Any

import pandas as pd
from tqdm import tqdm

from azure.identity import AzureCliCredential, DeviceCodeCredential, EnvironmentCredential
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.subscription import SubscriptionClient
from azure.core.exceptions import HttpResponseError

warnings.filterwarnings("ignore")

# ═══════════════════════════════════════════════════════════════════════
# LOGGING
# ═══════════════════════════════════════════════════════════════════════

logging.basicConfig(
    level=logging.WARNING,
    format="%(asctime)s  %(levelname)s  %(message)s",
    datefmt="%H:%M:%S",
)
log = logging.getLogger(__name__)

# ═══════════════════════════════════════════════════════════════════════
# CONFIGURATION
# ═══════════════════════════════════════════════════════════════════════

CONFIG = {
    "lookback_hours": 24,          # Default 24 hours
    "interval": "PT1H",            # PT1H, PT5M, PT15M
    "max_workers": 20,             # Parallel threads
    "inner_workers": 5,            # Metrics per account
    "output_dir": Path("."),
}

# ═══════════════════════════════════════════════════════════════════════
# SKU DATABASE (from deepseek script)
# ═══════════════════════════════════════════════════════════════════════

SKU_DATABASE = {
    "PremiumV2_LRS": {"tier": "Premium", "replication": "LRS", "max_iops": 80000, "max_throughput_mbps": 1250, "base_iops": 3000, "iops_per_tb": 500, "base_throughput_mbps": 40, "throughput_per_tb_mbps": 60},
    "PremiumV2_ZRS": {"tier": "Premium", "replication": "ZRS", "max_iops": 80000, "max_throughput_mbps": 1250, "base_iops": 3000, "iops_per_tb": 500, "base_throughput_mbps": 40, "throughput_per_tb_mbps": 60},
    "Premium_LRS": {"tier": "Premium", "replication": "LRS", "max_iops": 100000, "max_throughput_mbps": 2000, "base_iops": 120, "iops_per_gb": 0.5, "base_throughput_mbps": 25, "throughput_per_gb_mbps": 0.1},
    "Premium_ZRS": {"tier": "Premium", "replication": "ZRS", "max_iops": 100000, "max_throughput_mbps": 2000, "base_iops": 120, "iops_per_gb": 0.5, "base_throughput_mbps": 25, "throughput_per_gb_mbps": 0.1},
    "Standard_LRS": {"tier": "Standard", "replication": "LRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "Standard_ZRS": {"tier": "Standard", "replication": "ZRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "Standard_GRS": {"tier": "Standard", "replication": "GRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "Standard_RAGRS": {"tier": "Standard", "replication": "RA-GRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "Standard_GZRS": {"tier": "Standard", "replication": "GZRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "Standard_RAGZRS": {"tier": "Standard", "replication": "RA-GZRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.04, "base_throughput_mbps": 60, "throughput_per_gb_mbps": 0.05},
    "StandardV2_LRS": {"tier": "Standard", "replication": "LRS", "max_iops": 20000, "max_throughput_mbps": 1000, "base_iops": 500, "iops_per_gb": 0.03, "base_throughput_mbps": 50, "throughput_per_gb_mbps": 0.04},
}


def get_sku_details(sku_name: str) -> Optional[Dict]:
    """Get SKU details from database."""
    if not sku_name:
        return None
    sku_normalized = str(sku_name).upper()
    for key, details in SKU_DATABASE.items():
        if key.upper() in sku_normalized or sku_normalized in key.upper():
            return details
    if "PREMIUM" in sku_normalized:
        return SKU_DATABASE.get("Premium_LRS")
    elif "STANDARD" in sku_normalized:
        return SKU_DATABASE.get("Standard_LRS")
    return None


def calculate_estimated_iops(sku_name: str, capacity_gb: float) -> int:
    """Calculate estimated IOPS based on SKU and capacity."""
    if not isinstance(capacity_gb, (int, float)) or capacity_gb <= 0:
        return 0
    
    sku_details = get_sku_details(sku_name)
    if not sku_details:
        return 0
    
    if "PremiumV2" in str(sku_name):
        base_iops = sku_details.get("base_iops", 3000)
        iops_per_tb = sku_details.get("iops_per_tb", 500)
        capacity_tb = capacity_gb / 1024
        estimated = base_iops + (capacity_tb * iops_per_tb) if capacity_tb > 1 else base_iops
        return min(int(estimated), sku_details.get("max_iops", 80000))
    elif "Premium" in str(sku_name):
        iops_per_gb = sku_details.get("iops_per_gb", 0.5)
        estimated = sku_details.get("base_iops", 120) + (capacity_gb * iops_per_gb)
        return min(int(estimated), sku_details.get("max_iops", 100000))
    else:
        iops_per_gb = sku_details.get("iops_per_gb", 0.04)
        estimated = sku_details.get("base_iops", 500) + (capacity_gb * iops_per_gb)
        return min(int(estimated), sku_details.get("max_iops", 20000))


def calculate_estimated_throughput(sku_name: str, capacity_gb: float) -> int:
    """Calculate estimated throughput in MBps."""
    if not isinstance(capacity_gb, (int, float)) or capacity_gb <= 0:
        return 0
    
    sku_details = get_sku_details(sku_name)
    if not sku_details:
        return 0
    
    if "PremiumV2" in str(sku_name):
        base_tp = sku_details.get("base_throughput_mbps", 40)
        tp_per_tb = sku_details.get("throughput_per_tb_mbps", 60)
        capacity_tb = capacity_gb / 1024
        estimated = base_tp + (capacity_tb * tp_per_tb)
        return min(int(estimated), sku_details.get("max_throughput_mbps", 1250))
    elif "Premium" in str(sku_name):
        base_tp = sku_details.get("base_throughput_mbps", 25)
        tp_per_gb = sku_details.get("throughput_per_gb_mbps", 0.1)
        estimated = base_tp + (capacity_gb * tp_per_gb)
        return min(int(estimated), sku_details.get("max_throughput_mbps", 2000))
    else:
        base_tp = sku_details.get("base_throughput_mbps", 60)
        tp_per_gb = sku_details.get("throughput_per_gb_mbps", 0.05)
        estimated = base_tp + (capacity_gb * tp_per_gb)
        return min(int(estimated), sku_details.get("max_throughput_mbps", 1000))


# ═══════════════════════════════════════════════════════════════════════
# METRICS COLLECTOR (WORKING VERSION from deepseek)
# ═══════════════════════════════════════════════════════════════════════

def get_metric_value(monitor_client, resource_id: str, metric_name: str,
                     start_time: datetime, end_time: datetime, interval: str,
                     aggregation: str = "Average", namespace: str = None):
    """Query a single metric with reliable error handling."""
    try:
        kwargs = {
            "resource_uri": resource_id,
            "timespan": f"{start_time.isoformat()}/{end_time.isoformat()}",
            "interval": interval,
            "metricnames": metric_name,
            "aggregation": aggregation,
        }
        if namespace:
            kwargs["metricnamespace"] = namespace
        
        response = monitor_client.metrics.list(**kwargs)
        
        values = []
        for metric in response.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    v = None
                    if aggregation == "Average" and dp.average is not None:
                        v = dp.average
                    elif aggregation == "Total" and dp.total is not None:
                        v = dp.total
                    elif aggregation == "Maximum" and dp.maximum is not None:
                        v = dp.maximum
                    elif aggregation == "Minimum" and dp.minimum is not None:
                        v = dp.minimum
                    
                    if v is not None:
                        values.append(float(v))
        
        if values:
            return {
                "average": sum(values) / len(values),
                "total": sum(values),
                "maximum": max(values),
                "minimum": min(values),
                "count": len(values),
                "latest": values[-1] if values else None,
                "values": values
            }
        return None
        
    except Exception as e:
        return None


def get_actual_iops(monitor_client, resource_id: str, start_time: datetime,
                    end_time: datetime, interval: str) -> Optional[Dict]:
    """Calculate actual IOPS from transaction metrics."""
    # Get total operations
    transactions = get_metric_value(
        monitor_client, resource_id, "Transactions",
        start_time, end_time, interval, "Total"
    )
    
    if not transactions:
        return None
    
    window_seconds = (end_time - start_time).total_seconds()
    avg_iops = transactions.get("total", 0) / window_seconds if window_seconds > 0 else 0
    
    # Get peak IOPS (maximum in any interval)
    interval_seconds = 3600 if interval == "PT1H" else 300 if interval == "PT5M" else 900
    peak_iops = 0
    if transactions.get("values") and interval_seconds > 0:
        peak_iops = max(transactions["values"]) / interval_seconds
    
    return {
        "average_iops": round(avg_iops, 2),
        "peak_iops": round(peak_iops, 2),
        "total_transactions": int(transactions.get("total", 0)),
        "max_transactions_per_interval": int(transactions.get("maximum", 0)),
    }


def get_actual_throughput(monitor_client, resource_id: str, start_time: datetime,
                          end_time: datetime, interval: str) -> Optional[Dict]:
    """Calculate actual throughput in MBps."""
    ingress = get_metric_value(
        monitor_client, resource_id, "Ingress",
        start_time, end_time, interval, "Total"
    )
    egress = get_metric_value(
        monitor_client, resource_id, "Egress",
        start_time, end_time, interval, "Total"
    )
    
    if not ingress and not egress:
        return None
    
    window_seconds = (end_time - start_time).total_seconds()
    
    avg_ingress_mbps = (ingress.get("total", 0) / (1024 * 1024)) / window_seconds if ingress and window_seconds > 0 else 0
    avg_egress_mbps = (egress.get("total", 0) / (1024 * 1024)) / window_seconds if egress and window_seconds > 0 else 0
    
    interval_seconds = 3600 if interval == "PT1H" else 300 if interval == "PT5M" else 900
    peak_ingress_mbps = 0
    peak_egress_mbps = 0
    
    if ingress and ingress.get("values") and interval_seconds > 0:
        peak_ingress_mbps = (max(ingress["values"]) / (1024 * 1024)) / interval_seconds
    if egress and egress.get("values") and interval_seconds > 0:
        peak_egress_mbps = (max(egress["values"]) / (1024 * 1024)) / interval_seconds
    
    return {
        "average_ingress_mbps": round(avg_ingress_mbps, 2),
        "average_egress_mbps": round(avg_egress_mbps, 2),
        "peak_ingress_mbps": round(peak_ingress_mbps, 2),
        "peak_egress_mbps": round(peak_egress_mbps, 2),
    }


def get_latency_metrics(monitor_client, resource_id: str, start_time: datetime,
                        end_time: datetime, interval: str) -> Dict:
    """Get comprehensive latency metrics."""
    e2e_latency = get_metric_value(
        monitor_client, resource_id, "SuccessE2ELatency",
        start_time, end_time, interval, "Average"
    )
    server_latency = get_metric_value(
        monitor_client, resource_id, "SuccessServerLatency",
        start_time, end_time, interval, "Average"
    )
    
    result = {
        "avg_e2e_latency_ms": round(e2e_latency.get("average", 0), 2) if e2e_latency else 0,
        "max_e2e_latency_ms": round(e2e_latency.get("maximum", 0), 2) if e2e_latency else 0,
        "avg_server_latency_ms": round(server_latency.get("average", 0), 2) if server_latency else 0,
    }
    
    if result["avg_e2e_latency_ms"] > 0 and result["avg_server_latency_ms"] > 0:
        result["network_latency_ms"] = round(result["avg_e2e_latency_ms"] - result["avg_server_latency_ms"], 2)
    else:
        result["network_latency_ms"] = 0
    
    return result


# ═══════════════════════════════════════════════════════════════════════
# RECOMMENDATION FUNCTIONS
# ═══════════════════════════════════════════════════════════════════════

def get_recommendation(actual_iops: float, estimated_iops: int, account_name: str) -> str:
    """Generate performance recommendation based on metrics."""
    if actual_iops is None or estimated_iops == 0:
        return "INSUFFICIENT DATA — check Metric Reader role on this subscription"
    
    iops_util = (actual_iops / estimated_iops) * 100
    
    if iops_util > 90:
        return f"🔴 CRITICAL: IOPS utilization {iops_util:.1f}% > 90%. Upgrade SKU for {account_name} immediately."
    elif iops_util > 75:
        return f"🟡 HIGH: IOPS utilization {iops_util:.1f}% > 75%. Plan upgrade soon."
    elif iops_util > 60:
        return f"🟢 MEDIUM: IOPS utilization {iops_util:.1f}%. Monitor growth."
    elif iops_util < 20:
        return f"🟢 LOW: IOPS utilization {iops_util:.1f}% < 20%. Consider downgrading for cost savings."
    else:
        return f"✅ OPTIMAL: IOPS utilization {iops_util:.1f}% within healthy range."


# ═══════════════════════════════════════════════════════════════════════
# PARALLEL ACCOUNT PROCESSOR
# ═══════════════════════════════════════════════════════════════════════

def process_account(args: tuple) -> Dict:
    """Process a single storage account with parallel-safe authentication."""
    credential, sub_id, sub_name, acct, hours, interval = args
    
    name = acct.name
    rg = acct.id.split("/")[4]
    location = acct.location or ""
    sku_name = str(acct.sku.name) if acct.sku else "Unknown"
    kind = str(acct.kind) if acct.kind else "Unknown"
    resource_id = acct.id
    
    # Time window
    end_time = datetime.now(timezone.utc)
    start_time = end_time - timedelta(hours=hours)
    
    base = {
        "Subscription": sub_name,
        "SubscriptionId": sub_id,
        "ResourceGroup": rg,
        "StorageAccount": name,
        "Location": location,
        "SKU": sku_name,
        "Kind": kind,
        "ReportGeneratedUTC": datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ"),
        "LookbackHours": hours,
    }
    
    try:
        monitor_client = MonitorManagementClient(credential, sub_id)
        
        # Get capacity
        used_cap_metric = get_metric_value(
            monitor_client, resource_id, "UsedCapacity",
            start_time, end_time, interval, "Average"
        )
        used_capacity_gb = used_cap_metric.get("average", 0) / (1024**3) if used_cap_metric else 0
        
        # Calculate estimated IOPS
        estimated_iops = calculate_estimated_iops(sku_name, used_capacity_gb)
        estimated_throughput = calculate_estimated_throughput(sku_name, used_capacity_gb)
        
        # Get actual metrics
        actual_iops = get_actual_iops(monitor_client, resource_id, start_time, end_time, interval)
        actual_throughput = get_actual_throughput(monitor_client, resource_id, start_time, end_time, interval)
        latency_metrics = get_latency_metrics(monitor_client, resource_id, start_time, end_time, interval)
        
        # Calculate utilizations
        avg_iops = actual_iops.get("average_iops", 0) if actual_iops else 0
        peak_iops = actual_iops.get("peak_iops", 0) if actual_iops else 0
        iops_util = (avg_iops / estimated_iops * 100) if estimated_iops > 0 else 0
        
        throughput_util = 0
        if actual_throughput and estimated_throughput > 0:
            avg_tp = actual_throughput.get("average_ingress_mbps", 0) + actual_throughput.get("average_egress_mbps", 0)
            throughput_util = (avg_tp / estimated_throughput * 100)
        
        return {
            **base,
            "UsedCapacity_GB": round(used_capacity_gb, 2),
            "Estimated_IOPS": estimated_iops,
            "Estimated_Throughput_MBps": estimated_throughput,
            "Actual_Avg_IOPS": avg_iops,
            "Actual_Peak_IOPS": peak_iops,
            "Actual_Avg_Ingress_MBps": actual_throughput.get("average_ingress_mbps", 0) if actual_throughput else 0,
            "Actual_Avg_Egress_MBps": actual_throughput.get("average_egress_mbps", 0) if actual_throughput else 0,
            "Actual_Peak_Ingress_MBps": actual_throughput.get("peak_ingress_mbps", 0) if actual_throughput else 0,
            "Actual_Peak_Egress_MBps": actual_throughput.get("peak_egress_mbps", 0) if actual_throughput else 0,
            "Latency_Avg_E2E_ms": latency_metrics.get("avg_e2e_latency_ms", 0),
            "Latency_Avg_Server_ms": latency_metrics.get("avg_server_latency_ms", 0),
            "IOPS_Utilization_Pct": round(iops_util, 2),
            "Throughput_Utilization_Pct": round(throughput_util, 2),
            "IOPS_Recommendation": get_recommendation(avg_iops, estimated_iops, name),
            "DataStatus": "OK",
        }
        
    except HttpResponseError as exc:
        code = exc.error.code if exc.error else "Unknown"
        log.warning(f"Permission error {sub_name}/{name}: {code}")
        return {
            **base,
            "DataStatus": f"PERMISSION_ERROR:{code}",
            "IOPS_Recommendation": "INSUFFICIENT DATA — check Metric Reader role",
        }
    except Exception as exc:
        log.warning(f"Unexpected error {name}: {exc}")
        return {
            **base,
            "DataStatus": f"ERROR:{str(exc)[:50]}",
            "IOPS_Recommendation": "Error fetching data",
        }


# ═══════════════════════════════════════════════════════════════════════
# MAIN FUNCTION
# ═══════════════════════════════════════════════════════════════════════

def main():
    parser = argparse.ArgumentParser(description="Azure Storage Performance Report - Parallel Working Version")
    parser.add_argument("--auth", choices=["device", "cli", "env"], default="cli",
                        help="Auth method: device, cli (default), or env")
    parser.add_argument("--hours", type=int, default=24,
                        help=f"Lookback hours for metrics (default: 24)")
    parser.add_argument("--interval", default="PT1H", choices=["PT1H", "PT5M", "PT15M"],
                        help="Metrics interval (default: PT1H)")
    parser.add_argument("--workers", type=int, default=20,
                        help="Parallel workers (default: 20)")
    parser.add_argument("--output-dir", default=".", help="Output directory")
    args = parser.parse_args()
    
    output_dir = Path(args.output_dir)
    output_dir.mkdir(parents=True, exist_ok=True)
    
    print("=" * 80)
    print("  AZURE STORAGE PERFORMANCE REPORT (Parallel Working Version)")
    print("=" * 80)
    print(f"  Lookback     : Last {args.hours} hours")
    print(f"  Interval     : {args.interval}")
    print(f"  Workers      : {args.workers}")
    print(f"  Auth         : {args.auth}")
    print("=" * 80)
    
    # ── Authenticate ──────────────────────────────────────────────────
    print("\n[1/4] Authenticating...")
    try:
        if args.auth == "cli":
            credential = AzureCliCredential()
        elif args.auth == "env":
            credential = EnvironmentCredential()
        else:
            credential = DeviceCodeCredential()
        
        # Test token
        credential.get_token("https://management.azure.com/.default")
        print("   ✅ Authenticated")
    except Exception as e:
        print(f"   ❌ Authentication failed: {e}")
        print("   Run: az login")
        sys.exit(1)
    
    # ── Discover subscriptions ──────────────────────────────────────
    print("\n[2/4] Discovering subscriptions...")
    sub_client = SubscriptionClient(credential)
    subscriptions = []
    for sub in sub_client.subscriptions.list():
        if sub.state and sub.state.lower() == "enabled":
            subscriptions.append(sub)
    print(f"   Found {len(subscriptions)} enabled subscription(s)")
    
    if not subscriptions:
        print("   ❌ No subscriptions found")
        sys.exit(1)
    
    # ── List storage accounts ────────────────────────────────────────
    print("\n[3/4] Listing storage accounts...")
    work_items = []
    
    for sub in subscriptions:
        sub_id = sub.subscription_id
        sub_name = sub.display_name or sub_id
        try:
            storage_client = StorageManagementClient(credential, sub_id)
            accounts = list(storage_client.storage_accounts.list())
            print(f"   {sub_name[:50]:<50} : {len(accounts):>4} accounts")
            for acct in accounts:
                work_items.append((credential, sub_id, sub_name, acct, args.hours, args.interval))
        except Exception as e:
            print(f"   {sub_name[:50]:<50} : ⚠️  Error: {str(e)[:30]}")
    
    total = len(work_items)
    print(f"\n   Total accounts to process: {total}")
    
    if total == 0:
        print("   ❌ No accounts found. Check permissions.")
        sys.exit(1)
    
    # ── Fetch metrics in parallel ────────────────────────────────────
    print(f"\n[4/4] Fetching metrics ({args.workers} parallel workers)...")
    print("-" * 80)
    
    records = []
    with ThreadPoolExecutor(max_workers=args.workers) as executor:
        futures = {executor.submit(process_account, item): item for item in work_items}
        
        with tqdm(total=len(futures), unit="acct", ncols=80,
                  bar_format="{l_bar}{bar}| {n_fmt}/{total_fmt} [{elapsed}<{remaining}]") as bar:
            for future in as_completed(futures):
                try:
                    result = future.result()
                    if result:
                        records.append(result)
                except Exception as e:
                    log.warning(f"Worker failed: {e}")
                bar.update(1)
    
    # ── Save results ─────────────────────────────────────────────────
    if not records:
        print("\n   ❌ No data collected. Check permissions.")
        sys.exit(1)
    
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    df = pd.DataFrame(records)
    
    # Sort by IOPS utilization (descending)
    if "IOPS_Utilization_Pct" in df.columns:
        df = df.sort_values("IOPS_Utilization_Pct", ascending=False)
    
    # Output files
    csv_path = output_dir / f"storage_iops_report_{timestamp}.csv"
    xlsx_path = output_dir / f"storage_iops_report_{timestamp}.xlsx"
    
    df.to_csv(csv_path, index=False, encoding="utf-8-sig")
    print(f"   ✅ CSV: {csv_path.name}")
    
    # Excel with multiple sheets
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Complete Report", index=False)
        
        # IOPS Analysis
        iops_cols = ["StorageAccount", "Subscription", "SKU", "UsedCapacity_GB",
                     "Estimated_IOPS", "Actual_Avg_IOPS", "Actual_Peak_IOPS",
                     "IOPS_Utilization_Pct", "IOPS_Recommendation"]
        iops_df = df[[c for c in iops_cols if c in df.columns]]
        iops_df.to_excel(writer, sheet_name="IOPS Analysis", index=False)
        
        # Throughput Analysis
        tp_cols = ["StorageAccount", "SKU", "Estimated_Throughput_MBps",
                   "Actual_Avg_Ingress_MBps", "Actual_Peak_Ingress_MBps",
                   "Throughput_Utilization_Pct"]
        tp_df = df[[c for c in tp_cols if c in df.columns]]
        tp_df.to_excel(writer, sheet_name="Throughput Analysis", index=False)
        
        # Latency Analysis
        lat_cols = ["StorageAccount", "SKU", "Latency_Avg_E2E_ms", 
                    "Latency_Avg_Server_ms"]
        lat_df = df[[c for c in lat_cols if c in df.columns]]
        lat_df.to_excel(writer, sheet_name="Latency Analysis", index=False)
    
    print(f"   ✅ Excel: {xlsx_path.name}")
    
    # ── Summary ──────────────────────────────────────────────────────
    print("\n" + "=" * 80)
    print("  SUMMARY")
    print("=" * 80)
    
    total_records = len(df)
    with_data = df[df["Actual_Avg_IOPS"] > 0].shape[0] if "Actual_Avg_IOPS" in df.columns else 0
    
    print(f"   Total accounts processed : {total_records:,}")
    print(f"   Accounts with IOPS data  : {with_data:,}")
    
    if "IOPS_Utilization_Pct" in df.columns:
        avg_util = df["IOPS_Utilization_Pct"].mean()
        max_util = df["IOPS_Utilization_Pct"].max()
        print(f"   Average IOPS utilization : {avg_util:.1f}%")
        print(f"   Max IOPS utilization     : {max_util:.1f}%")
        
        # Health status
        critical = df[df["IOPS_Utilization_Pct"] > 90].shape[0]
        high = df[(df["IOPS_Utilization_Pct"] > 75) & (df["IOPS_Utilization_Pct"] <= 90)].shape[0]
        optimal = df[(df["IOPS_Utilization_Pct"] >= 20) & (df["IOPS_Utilization_Pct"] <= 75)].shape[0]
        low = df[df["IOPS_Utilization_Pct"] < 20].shape[0]
        
        print(f"\n   Performance Health:")
        print(f"   🔴 Critical (>90%)    : {critical:>4}")
        print(f"   🟡 High (75-90%)      : {high:>4}")
        print(f"   🟢 Optimal (20-75%)   : {optimal:>4}")
        print(f"   🟢 Low (<20%)         : {low:>4}")
    
    print("\n" + "=" * 80)
    print("  ✅ Report complete!")
    print(f"  📁 Output: {output_dir}")
    print("=" * 80)


if __name__ == "__main__":
    main()