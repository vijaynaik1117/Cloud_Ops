"""
Azure VM CPU & Memory Utilization - Last 3 Months
Fetches metrics from Azure Monitor and exports to Excel.

Requirements:
    pip install azure-identity azure-mgmt-monitor azure-mgmt-compute azure-mgmt-resource openpyxl pandas

Usage:
    python get_vm_utilization.py
"""

import pandas as pd
from datetime import datetime, timezone, timedelta
from azure.identity import AzureCliCredential, DefaultAzureCredential
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.resource import SubscriptionClient
import warnings
warnings.filterwarnings("ignore")

# ─────────────────────────────────────────────
# CONFIGURATION
# ─────────────────────────────────────────────

VM_NAMES = [
    "GB-CG-P-AP009",
    "NL-HQ-P-AP007",
    "NL-HQ-P-AP008",
    "NL-HQ-P-AP037",
    "NL-HQ-P-AP038",
    "GB-CG-P-AP005",
    "GB-CG-P-AP006",
    "GB-CG-P-AP003",
    "GB-CG-P-AP004",
    "GB-CG-P-AP010",
    "GB-CG-P-AP011",
    "GB-CG-P-AP001",
    "GB-CG-P-AP002",
    "GB-CG-P-AP012",
    "GB-CG-P-AP013",
    "GB-CG-P-DB001",
    "GB-CG-P-DB002",
]

OUTPUT_FILE   = "vm_utilization_3months.xlsx"
INTERVAL      = "P1D"       # Daily granularity (use "PT1H" for hourly)
MONTHS_BACK   = 3

# ─────────────────────────────────────────────
# HELPERS
# ─────────────────────────────────────────────

def get_time_range():
    end   = datetime.now(timezone.utc)
    start = end - timedelta(days=MONTHS_BACK * 30)
    return start, end


def get_all_vms(credential):
    """Search all subscriptions for the target VMs. Returns dict vmName -> vm info."""
    sub_client = SubscriptionClient(credential)
    found = {}

    print("Scanning subscriptions for target VMs...")
    for sub in sub_client.subscriptions.list():
        sub_id   = sub.subscription_id
        sub_name = sub.display_name
        try:
            compute = ComputeManagementClient(credential, sub_id)
            for vm in compute.virtual_machines.list_all():
                if vm.name in VM_NAMES and vm.name not in found:
                    rg = vm.id.split("/")[4]
                    found[vm.name] = {
                        "subscription_id":   sub_id,
                        "subscription_name": sub_name,
                        "resource_group":    rg,
                        "location":          vm.location,
                        "resource_id":       vm.id,
                        "os_type":           vm.storage_profile.os_disk.os_type,
                    }
                    print(f"  Found: {vm.name} | Sub: {sub_name} | RG: {rg}")
        except Exception as e:
            print(f"  WARNING: Could not scan subscription {sub_name}: {e}")

    return found


def fetch_metric(monitor_client, resource_id, metric_name, start, end):
    """Fetch a single metric and return list of (timestamp, avg, min, max)."""
    try:
        response = monitor_client.metrics.list(
            resource_uri   = resource_id,
            timespan       = f"{start.isoformat()}/{end.isoformat()}",
            interval       = INTERVAL,
            metricnames    = metric_name,
            aggregation    = "Average,Minimum,Maximum",
        )
        rows = []
        for metric in response.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    if dp.average is not None:
                        rows.append({
                            "Timestamp": dp.time_stamp.strftime("%Y-%m-%d"),
                            "Average":   round(dp.average, 2),
                            "Minimum":   round(dp.minimum, 2) if dp.minimum is not None else None,
                            "Maximum":   round(dp.maximum, 2) if dp.maximum is not None else None,
                        })
        return rows
    except Exception as e:
        print(f"    WARNING fetching {metric_name}: {e}")
        return []


def get_memory_metric_name(os_type):
    """
    Memory metric names differ by OS and agent.
    Azure Monitor Agent writes to these namespaces.
    """
    if str(os_type).lower() == "windows":
        return r"\Memory\% Committed Bytes In Use"
    else:
        return r"\Memory\% Used Memory"


# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

def main():
    print("=" * 60)
    print(" Azure VM CPU & Memory Utilization — Last 3 Months")
    print("=" * 60)

    # Authenticate
    print("\nAuthenticating...")
    try:
        credential = AzureCliCredential()
        SubscriptionClient(credential).subscriptions.list().__next__()
        print("Using AzureCliCredential (az login session).")
    except Exception:
        credential = DefaultAzureCredential()
        print("Using DefaultAzureCredential.")

    start, end = get_time_range()
    print(f"Time range: {start.date()} → {end.date()}\n")

    # Discover VMs across all subscriptions
    vm_map = get_all_vms(credential)
    not_found = [v for v in VM_NAMES if v not in vm_map]
    if not_found:
        print(f"\nWARNING: Could not find {len(not_found)} VM(s): {', '.join(not_found)}")

    # Collect metrics
    summary_rows  = []
    daily_rows    = []
    cached_clients = {}

    for vm_name in VM_NAMES:
        if vm_name not in vm_map:
            summary_rows.append({
                "VMName": vm_name, "Subscription": "-", "ResourceGroup": "-",
                "OS": "-", "Location": "-",
                "CPU_Avg_%": "-", "CPU_Min_%": "-", "CPU_Max_%": "-",
                "Mem_Avg_%": "-", "Mem_Min_%": "-", "Mem_Max_%": "-",
                "Status": "NOT FOUND",
            })
            continue

        info   = vm_map[vm_name]
        sub_id = info["subscription_id"]

        print(f"\n[{vm_name}] Fetching metrics...")

        # Reuse monitor client per subscription
        if sub_id not in cached_clients:
            cached_clients[sub_id] = MonitorManagementClient(credential, sub_id)
        monitor = cached_clients[sub_id]

        # CPU
        cpu_data = fetch_metric(monitor, info["resource_id"],
                                "Percentage CPU", start, end)

        # Memory — uses Azure Monitor Agent guest metrics namespace
        mem_data = fetch_metric(monitor, info["resource_id"],
                                "Available Memory Bytes", start, end)

        # Build daily rows
        cpu_by_date = {r["Timestamp"]: r for r in cpu_data}
        mem_by_date = {r["Timestamp"]: r for r in mem_data}
        all_dates   = sorted(set(list(cpu_by_date.keys()) + list(mem_by_date.keys())))

        for date in all_dates:
            cpu = cpu_by_date.get(date, {})
            mem = mem_by_date.get(date, {})
            daily_rows.append({
                "Date":            date,
                "VMName":          vm_name,
                "Subscription":    info["subscription_name"],
                "ResourceGroup":   info["resource_group"],
                "OS":              info["os_type"],
                "CPU_Avg_%":       cpu.get("Average", "-"),
                "CPU_Min_%":       cpu.get("Minimum", "-"),
                "CPU_Max_%":       cpu.get("Maximum", "-"),
                "MemAvailableGB":  round(mem["Average"] / (1024**3), 2) if mem.get("Average") else "-",
                "MemMinGB":        round(mem["Minimum"] / (1024**3), 2) if mem.get("Minimum") else "-",
                "MemMaxGB":        round(mem["Maximum"] / (1024**3), 2) if mem.get("Maximum") else "-",
            })

        # Summary (aggregate over 3 months)
        def safe_avg(data, key):
            vals = [r[key] for r in data if isinstance(r.get(key), (int, float))]
            return round(sum(vals) / len(vals), 2) if vals else "-"

        def safe_min(data, key):
            vals = [r[key] for r in data if isinstance(r.get(key), (int, float))]
            return round(min(vals), 2) if vals else "-"

        def safe_max(data, key):
            vals = [r[key] for r in data if isinstance(r.get(key), (int, float))]
            return round(max(vals), 2) if vals else "-"

        cpu_avg = safe_avg(cpu_data, "Average")
        mem_avg_bytes = safe_avg(mem_data, "Average")
        mem_avg = round(mem_avg_bytes / (1024**3), 2) if isinstance(mem_avg_bytes, float) else "-"

        summary_rows.append({
            "VMName":          vm_name,
            "Subscription":    info["subscription_name"],
            "ResourceGroup":   info["resource_group"],
            "OS":              info["os_type"],
            "Location":        info["location"],
            "CPU_Avg_%":       cpu_avg,
            "CPU_Min_%":       safe_min(cpu_data, "Minimum"),
            "CPU_Max_%":       safe_max(cpu_data, "Maximum"),
            "MemAvail_Avg_GB": mem_avg,
            "DataPoints_CPU":  len(cpu_data),
            "DataPoints_Mem":  len(mem_data),
            "Status":          "OK" if cpu_data else "NO DATA",
        })

        status = "OK" if cpu_data else "NO DATA"
        print(f"  CPU avg: {cpu_avg}% | Mem avail avg: {mem_avg} GB | Status: {status}")

    # ─────────────────────────────────────────────
    # EXPORT TO EXCEL
    # ─────────────────────────────────────────────
    print(f"\nExporting to {OUTPUT_FILE} ...")

    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        # Sheet 1: Summary
        df_summary = pd.DataFrame(summary_rows)
        df_summary.to_excel(writer, sheet_name="Summary", index=False)

        # Sheet 2: Daily Detail
        if daily_rows:
            df_daily = pd.DataFrame(daily_rows)
            df_daily.to_excel(writer, sheet_name="Daily Detail", index=False)

        # Sheet 3: CPU only pivot
        if daily_rows:
            df_cpu = pd.DataFrame(daily_rows)[["Date", "VMName", "CPU_Avg_%"]]
            df_cpu_pivot = df_cpu.pivot(index="Date", columns="VMName", values="CPU_Avg_%")
            df_cpu_pivot.to_excel(writer, sheet_name="CPU Pivot")

        # Auto-size columns
        for sheet_name in writer.sheets:
            ws = writer.sheets[sheet_name]
            for col in ws.columns:
                max_len = max((len(str(cell.value)) for cell in col if cell.value), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 4, 40)

            # Bold header row
            for cell in ws[1]:
                cell.font = cell.font.copy(bold=True)

    # Summary print
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    ok      = sum(1 for r in summary_rows if r["Status"] == "OK")
    nodata  = sum(1 for r in summary_rows if r["Status"] == "NO DATA")
    notfnd  = sum(1 for r in summary_rows if r["Status"] == "NOT FOUND")
    print(f"Total VMs  : {len(VM_NAMES)}")
    print(f"Data found : {ok}")
    print(f"No data    : {nodata}  (VM exists but no metrics — check AMA/DCR)")
    print(f"Not found  : {notfnd} (VM not found in any subscription)")
    print(f"\nOutput saved to: {OUTPUT_FILE}")
    print("\nSheets: Summary | Daily Detail | CPU Pivot")


if __name__ == "__main__":
    main()
