"""
Azure VM CPU & Memory Utilization Report - Last 3 Months
=========================================================
Reads VM names from a .xlsx or .txt file, fetches metrics from Azure Monitor,
and exports a detailed + summary report to Excel.

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-monitor
               azure-mgmt-resource openpyxl pandas

Input file formats supported:
    - Excel (.xlsx): Column named 'VMName' (or first column used automatically)
    - Text  (.txt) : One VM name per line

Usage:
    python fetch_vm_metrics.py --input vm_list.xlsx
    python fetch_vm_metrics.py --input vm_list.txt
    python fetch_vm_metrics.py --input vm_list.xlsx --output report.xlsx
"""

import argparse
import sys
from datetime import datetime, timezone, timedelta
from pathlib import Path

import pandas as pd
from azure.identity import AzureCliCredential, DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.resource import SubscriptionClient


# ─────────────────────────────────────────────────────────────
# CONFIG
# ─────────────────────────────────────────────────────────────
LOOKBACK_DAYS   = 90        # 3 months
INTERVAL        = "PT1H"    # Hourly granularity (use P1D for daily)
OUTPUT_FILE     = "vm_utilization_report.xlsx"

METRICS = {
    "Percentage CPU":          "CPU_Avg_%",
    "Available Memory Bytes":  "MemAvail_Avg_GB",
}


# ─────────────────────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────────────────────

def load_vm_names(path: str) -> list:
    p = Path(path)
    if not p.exists():
        print(f"ERROR: Input file not found: {path}")
        sys.exit(1)

    if p.suffix.lower() in (".xlsx", ".xls"):
        df = pd.read_excel(p)
        # Use column named 'VMName' if present, else first column
        col = "VMName" if "VMName" in df.columns else df.columns[0]
        return [str(v).strip() for v in df[col].dropna() if str(v).strip()]
    elif p.suffix.lower() == ".txt":
        return [line.strip() for line in p.read_text().splitlines()
                if line.strip() and not line.startswith("#")]
    else:
        print(f"ERROR: Unsupported file type '{p.suffix}'. Use .xlsx or .txt")
        sys.exit(1)


def get_credential():
    try:
        cred = AzureCliCredential()
        # Quick validation
        SubscriptionClient(cred).subscriptions.list().__next__()
        return cred
    except Exception:
        print("AzureCliCredential failed, trying DefaultAzureCredential...")
        return DefaultAzureCredential()


def find_vm(credential, vm_name: str, all_subscriptions: list):
    """Search all subscriptions for the VM, return (sub_id, resource_group, vm_obj)."""
    for sub in all_subscriptions:
        try:
            compute = ComputeManagementClient(credential, sub.subscription_id)
            for vm in compute.virtual_machines.list_all():
                if vm.name.lower() == vm_name.lower():
                    rg = vm.id.split("/")[4]
                    return sub.subscription_id, rg, vm
        except Exception:
            continue
    return None, None, None


def bytes_to_gb(value):
    return round(value / (1024 ** 3), 2) if value is not None else None


def fetch_metric(monitor_client, resource_id: str, metric_name: str,
                 start_time: datetime, end_time: datetime) -> dict:
    """Fetch a single metric and return avg/max/min."""
    try:
        response = monitor_client.metrics.list(
            resource_uri=resource_id,
            timespan=f"{start_time.isoformat()}/{end_time.isoformat()}",
            interval=INTERVAL,
            metricnames=metric_name,
            aggregation="Average,Maximum,Minimum",
        )
        values = []
        for metric in response.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    if dp.average is not None:
                        values.append({
                            "timestamp": dp.time_stamp,
                            "average":   dp.average,
                            "maximum":   dp.maximum,
                            "minimum":   dp.minimum,
                        })
        return values
    except Exception as e:
        print(f"    WARNING: Could not fetch '{metric_name}': {e}")
        return []


def summarize(values: list, is_memory_bytes=False) -> dict:
    if not values:
        return {"avg": None, "max": None, "min": None, "p95": None, "samples": 0}

    avgs = [v["average"] for v in values if v["average"] is not None]
    maxs = [v["maximum"] for v in values if v["maximum"] is not None]
    mins = [v["minimum"] for v in values if v["minimum"] is not None]

    if not avgs:
        return {"avg": None, "max": None, "min": None, "p95": None, "samples": 0}

    s = pd.Series(avgs)
    result = {
        "avg":     round(s.mean(), 2),
        "max":     round(max(maxs), 2) if maxs else None,
        "min":     round(min(mins), 2) if mins else None,
        "p95":     round(s.quantile(0.95), 2),
        "samples": len(avgs),
    }
    if is_memory_bytes:
        result = {k: bytes_to_gb(v) if isinstance(v, float) else v
                  for k, v in result.items()}
    return result


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Azure VM CPU & Memory Report")
    parser.add_argument("--input",  "-i", required=True, help="Path to .xlsx or .txt VM list")
    parser.add_argument("--output", "-o", default=OUTPUT_FILE, help="Output Excel report path")
    args = parser.parse_args()

    print("=" * 60)
    print(" Azure VM Utilization Report — Last 3 Months")
    print("=" * 60)

    # Time range
    end_time   = datetime.now(timezone.utc)
    start_time = end_time - timedelta(days=LOOKBACK_DAYS)
    print(f"Period : {start_time.date()} → {end_time.date()}")

    # Load VM list
    vm_names = load_vm_names(args.input)
    print(f"VMs    : {len(vm_names)} loaded from {args.input}\n")

    # Auth
    print("Authenticating...")
    credential   = get_credential()
    sub_client   = SubscriptionClient(credential)
    all_subs     = list(sub_client.subscriptions.list())
    print(f"Found {len(all_subs)} subscription(s)\n")

    summary_rows  = []
    detailed_rows = []

    for vm_name in vm_names:
        print(f"{'─'*55}")
        print(f"Processing: {vm_name}")

        # Find VM across subscriptions
        sub_id, rg, vm_obj = find_vm(credential, vm_name, all_subs)

        if not sub_id:
            print(f"  NOT FOUND in any subscription")
            summary_rows.append({
                "VMName": vm_name, "SubscriptionId": "-", "ResourceGroup": "-",
                "Location": "-", "OsType": "-", "VMSize": "-",
                "CPU_Avg_%": None, "CPU_Max_%": None, "CPU_P95_%": None,
                "MemAvail_Avg_GB": None, "MemAvail_Min_GB": None,
                "DataPoints": 0, "Status": "NOT FOUND",
            })
            continue

        location = vm_obj.location
        os_type  = vm_obj.storage_profile.os_disk.os_type
        vm_size  = vm_obj.hardware_profile.vm_size
        print(f"  Found  : {rg} | {location} | {os_type} | {vm_size}")

        monitor = MonitorManagementClient(credential, sub_id)
        resource_id = vm_obj.id

        # ── CPU ──────────────────────────────────────────────
        print(f"  Fetching CPU metrics...")
        cpu_data = fetch_metric(monitor, resource_id, "Percentage CPU", start_time, end_time)
        cpu_sum  = summarize(cpu_data)
        print(f"  CPU    : avg={cpu_sum['avg']}% | max={cpu_sum['max']}% | p95={cpu_sum['p95']}% | samples={cpu_sum['samples']}")

        # ── Memory ───────────────────────────────────────────
        # Note: Memory requires Azure Monitor Agent (AMA) to be installed
        print(f"  Fetching Memory metrics...")
        mem_data = fetch_metric(monitor, resource_id, "Available Memory Bytes", start_time, end_time)
        mem_sum  = summarize(mem_data, is_memory_bytes=True)
        print(f"  Memory : avail_avg={mem_sum['avg']}GB | avail_min={mem_sum['min']}GB | samples={mem_sum['samples']}")

        # ── Summary row ──────────────────────────────────────
        summary_rows.append({
            "VMName":           vm_name,
            "SubscriptionId":   sub_id,
            "ResourceGroup":    rg,
            "Location":         location,
            "OsType":           str(os_type),
            "VMSize":           vm_size,
            "CPU_Avg_%":        cpu_sum["avg"],
            "CPU_Max_%":        cpu_sum["max"],
            "CPU_Min_%":        cpu_sum["min"],
            "CPU_P95_%":        cpu_sum["p95"],
            "MemAvail_Avg_GB":  mem_sum["avg"],
            "MemAvail_Max_GB":  mem_sum["max"],
            "MemAvail_Min_GB":  mem_sum["min"],
            "DataPoints":       cpu_sum["samples"],
            "Status":           "SUCCESS" if cpu_sum["samples"] > 0 else "NO DATA",
        })

        # ── Detailed rows (hourly) ────────────────────────────
        for dp in cpu_data:
            # Match memory data point by timestamp
            mem_dp = next((m for m in mem_data if m["timestamp"] == dp["timestamp"]), {})
            mem_avail_gb = bytes_to_gb(mem_dp.get("average"))

            detailed_rows.append({
                "VMName":         vm_name,
                "Timestamp":      dp["timestamp"],
                "CPU_Avg_%":      round(dp["average"], 2) if dp["average"] else None,
                "CPU_Max_%":      round(dp["maximum"], 2) if dp.get("maximum") else None,
                "CPU_Min_%":      round(dp["minimum"], 2) if dp.get("minimum") else None,
                "MemAvail_GB":    mem_avail_gb,
            })

    # ─────────────────────────────────────────────────────────
    # Export to Excel
    # ─────────────────────────────────────────────────────────
    print(f"\n{'='*60}")
    print(f"Exporting report to: {args.output}")

    summary_df  = pd.DataFrame(summary_rows)
    detailed_df = pd.DataFrame(detailed_rows)

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        summary_df.to_excel(writer,  sheet_name="Summary",  index=False)
        detailed_df.to_excel(writer, sheet_name="Detailed", index=False)

        # Auto-size columns
        for sheet_name in ["Summary", "Detailed"]:
            ws = writer.sheets[sheet_name]
            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 40)

    # Print summary table
    print("\nSUMMARY:")
    print(summary_df[["VMName", "CPU_Avg_%", "CPU_Max_%", "CPU_P95_%",
                       "MemAvail_Avg_GB", "MemAvail_Min_GB", "Status"]].to_string(index=False))

    total   = len(summary_rows)
    success = sum(1 for r in summary_rows if r["Status"] == "SUCCESS")
    nodata  = sum(1 for r in summary_rows if r["Status"] == "NO DATA")
    notfound= sum(1 for r in summary_rows if r["Status"] == "NOT FOUND")

    print(f"\nTotal: {total} | Success: {success} | No Data: {nodata} | Not Found: {notfound}")
    print(f"Report saved: {args.output}  (Sheets: Summary, Detailed)")


if __name__ == "__main__":
    main()
