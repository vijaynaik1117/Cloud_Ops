"""
Azure VM CPU & Memory Utilization Report - Last 3 Months (v2)
=============================================================
Fixed for Linux VMs:
  - CPU: Uses correct metric name and namespace for Linux
  - Memory: Falls back to multiple metric names (AMA guest metrics)
  - Debug mode to diagnose what metrics are actually available

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-monitor
               azure-mgmt-resource openpyxl pandas

Usage:
    python fetch_vm_metrics_v2.py --input vm_list.xlsx
    python fetch_vm_metrics_v2.py --input vm_list.xlsx --debug    # show available metrics
    python fetch_vm_metrics_v2.py --input vm_list.txt --output report.xlsx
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
LOOKBACK_DAYS = 90      # 3 months
INTERVAL      = "P1D"   # Daily averages (use PT1H for hourly — more data, slower)

# CPU metric — works for both Windows and Linux natively
CPU_METRIC = "Percentage CPU"

# Memory metrics to try in order (first one with data wins)
# Standard namespace (Windows native + Linux with AMA)
MEMORY_METRICS_STANDARD = [
    "Available Memory Bytes",       # Windows native / Linux AMA
    "Memory Available Bytes",       # alternate name
]
# Guest OS namespace (requires AMA on Linux)
MEMORY_METRICS_GUEST = [
    r"Memory\% Used Memory",
    r"Memory\Available MBytes Memory",
    r"Memory\Available Bytes",
    "mem_used_percent",
]
GUEST_NAMESPACE = "azure.vm.linux.guestmetrics"
WIN_GUEST_NAMESPACE = "azure.vm.windows.guestmetrics"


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
        col = "VMName" if "VMName" in df.columns else df.columns[0]
        return [str(v).strip() for v in df[col].dropna() if str(v).strip()]
    elif p.suffix.lower() == ".txt":
        return [l.strip() for l in p.read_text().splitlines()
                if l.strip() and not l.startswith("#")]
    else:
        print(f"ERROR: Unsupported file type '{p.suffix}'. Use .xlsx or .txt")
        sys.exit(1)


def get_credential():
    try:
        cred = AzureCliCredential()
        SubscriptionClient(cred).subscriptions.list().__next__()
        return cred
    except Exception:
        return DefaultAzureCredential()


def find_vm(credential, vm_name, all_subscriptions):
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


def list_available_metrics(monitor_client, resource_id, namespace=None):
    """List all metrics available for a resource (debug helper)."""
    try:
        kwargs = {"resource_uri": resource_id}
        if namespace:
            kwargs["metricnamespace"] = namespace
        result = monitor_client.metric_definitions.list(**kwargs)
        return [(m.name.value, m.namespace) for m in result]
    except Exception as e:
        return []


def fetch_metric(monitor_client, resource_id, metric_name,
                 start_time, end_time, namespace=None):
    """Fetch metric data; return list of data points."""
    try:
        kwargs = dict(
            resource_uri=resource_id,
            timespan=f"{start_time.isoformat()}/{end_time.isoformat()}",
            interval=INTERVAL,
            metricnames=metric_name,
            aggregation="Average,Maximum,Minimum",
        )
        if namespace:
            kwargs["metricnamespace"] = namespace

        response = monitor_client.metrics.list(**kwargs)
        points = []
        for metric in response.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    if dp.average is not None:
                        points.append({
                            "timestamp": dp.time_stamp,
                            "average":   dp.average,
                            "maximum":   dp.maximum,
                            "minimum":   dp.minimum,
                        })
        return points
    except Exception as e:
        return []


def try_memory_metrics(monitor_client, resource_id, os_type, start_time, end_time):
    """Try multiple memory metric names; return (data, metric_name_used)."""
    # 1. Try standard namespace first
    for name in MEMORY_METRICS_STANDARD:
        data = fetch_metric(monitor_client, resource_id, name, start_time, end_time)
        if data:
            return data, name, "standard"

    # 2. Try guest OS namespace
    ns = WIN_GUEST_NAMESPACE if str(os_type) == "Windows" else GUEST_NAMESPACE
    for name in MEMORY_METRICS_GUEST:
        data = fetch_metric(monitor_client, resource_id, name, start_time, end_time,
                            namespace=ns)
        if data:
            return data, name, ns

    return [], None, None


def summarize(values, is_memory_bytes=False, is_percent_used=False):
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
        result = {k: bytes_to_gb(v) if isinstance(v, (int, float)) else v
                  for k, v in result.items()}
    return result


# ─────────────────────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(description="Azure VM CPU & Memory Report")
    parser.add_argument("--input",  "-i", required=True)
    parser.add_argument("--output", "-o", default="vm_utilization_report.xlsx")
    parser.add_argument("--debug",  "-d", action="store_true",
                        help="Print all available metrics for each VM (slow)")
    args = parser.parse_args()

    end_time   = datetime.now(timezone.utc)
    start_time = end_time - timedelta(days=LOOKBACK_DAYS)

    print("=" * 65)
    print(" Azure VM Utilization Report — Last 3 Months (v2)")
    print("=" * 65)
    print(f"Period  : {start_time.date()} → {end_time.date()}")
    print(f"Interval: {INTERVAL}  (P1D=daily, PT1H=hourly)")

    vm_names   = load_vm_names(args.input)
    print(f"VMs     : {len(vm_names)} loaded\n")

    print("Authenticating...")
    credential = get_credential()
    all_subs   = list(SubscriptionClient(credential).subscriptions.list())
    print(f"Subscriptions: {len(all_subs)} found\n")

    summary_rows  = []
    detailed_rows = []

    for vm_name in vm_names:
        print(f"{'─'*65}")
        print(f"▶ {vm_name}")

        sub_id, rg, vm_obj = find_vm(credential, vm_name, all_subs)

        if not sub_id:
            print(f"  ✗ NOT FOUND in any subscription")
            summary_rows.append({
                "VMName": vm_name, "Subscription": "-", "ResourceGroup": "-",
                "Location": "-", "OS": "-", "VMSize": "-",
                "CPU_Avg_%": None, "CPU_Min_%": None, "CPU_Max_%": None, "CPU_P95_%": None,
                "MemAvail_Avg_GB": None, "MemAvail_Min_GB": None,
                "Mem_MetricUsed": "-",
                "DataPoints_CPU": 0, "DataPoints_Mem": 0,
                "Status": "NOT FOUND",
            })
            continue

        os_type  = vm_obj.storage_profile.os_disk.os_type
        location = vm_obj.location
        vm_size  = vm_obj.hardware_profile.vm_size
        sub_name = next((s.display_name for s in all_subs
                         if s.subscription_id == sub_id), sub_id)
        print(f"  Found : {rg} | {location} | {os_type} | {vm_size}")

        monitor     = MonitorManagementClient(credential, sub_id)
        resource_id = vm_obj.id

        # Debug: list all available metrics
        if args.debug:
            print("  [DEBUG] Available metrics (standard namespace):")
            for name, ns in list_available_metrics(monitor, resource_id):
                print(f"          {ns} → {name}")
            guest_ns = GUEST_NAMESPACE if str(os_type) == "Linux" else WIN_GUEST_NAMESPACE
            print(f"  [DEBUG] Available metrics ({guest_ns}):")
            for name, ns in list_available_metrics(monitor, resource_id, guest_ns):
                print(f"          {ns} → {name}")

        # ── CPU ──────────────────────────────────────────────
        print(f"  CPU   : fetching '{CPU_METRIC}'...")
        cpu_data = fetch_metric(monitor, resource_id, CPU_METRIC, start_time, end_time)
        cpu_sum  = summarize(cpu_data)

        if cpu_sum["samples"] > 0:
            print(f"  CPU   : avg={cpu_sum['avg']}% | max={cpu_sum['max']}% "
                  f"| p95={cpu_sum['p95']}% | points={cpu_sum['samples']} ✓")
        else:
            print(f"  CPU   : NO DATA — VM may be stopped or metrics not collected")

        # ── Memory ───────────────────────────────────────────
        print(f"  Memory: trying multiple metric names...")
        mem_data, mem_metric_used, mem_ns = try_memory_metrics(
            monitor, resource_id, os_type, start_time, end_time)
        is_bytes = mem_metric_used in MEMORY_METRICS_STANDARD if mem_metric_used else False
        mem_sum  = summarize(mem_data, is_memory_bytes=is_bytes)

        if mem_sum["samples"] > 0:
            print(f"  Memory: avg={mem_sum['avg']}GB avail | min={mem_sum['min']}GB "
                  f"| points={mem_sum['samples']} ✓  [{mem_metric_used}]")
        else:
            print(f"  Memory: NO DATA — AMA agent likely not installed on this VM")
            mem_metric_used = "AMA not installed"

        # ── Status ───────────────────────────────────────────
        if cpu_sum["samples"] > 0 and mem_sum["samples"] > 0:
            status = "SUCCESS"
        elif cpu_sum["samples"] > 0:
            status = "CPU_ONLY (no AMA for memory)"
        elif mem_sum["samples"] > 0:
            status = "MEM_ONLY"
        else:
            status = "NO DATA"

        summary_rows.append({
            "VMName":           vm_name,
            "Subscription":     sub_name,
            "ResourceGroup":    rg,
            "Location":         location,
            "OS":               str(os_type),
            "VMSize":           vm_size,
            "CPU_Avg_%":        cpu_sum["avg"],
            "CPU_Min_%":        cpu_sum["min"],
            "CPU_Max_%":        cpu_sum["max"],
            "CPU_P95_%":        cpu_sum["p95"],
            "MemAvail_Avg_GB":  mem_sum["avg"],
            "MemAvail_Min_GB":  mem_sum["min"],
            "Mem_MetricUsed":   mem_metric_used or "none",
            "DataPoints_CPU":   cpu_sum["samples"],
            "DataPoints_Mem":   mem_sum["samples"],
            "Status":           status,
        })

        # ── Detailed rows ─────────────────────────────────────
        for dp in cpu_data:
            mem_dp = next((m for m in mem_data
                           if m["timestamp"] == dp["timestamp"]), {})
            raw_mem = mem_dp.get("average")
            mem_gb  = bytes_to_gb(raw_mem) if is_bytes and raw_mem else (
                      round(raw_mem, 2) if raw_mem else None)
            detailed_rows.append({
                "VMName":      vm_name,
                "Timestamp":   dp["timestamp"],
                "CPU_Avg_%":   round(dp["average"], 2) if dp["average"] is not None else None,
                "CPU_Max_%":   round(dp["maximum"], 2) if dp.get("maximum") is not None else None,
                "CPU_Min_%":   round(dp["minimum"], 2) if dp.get("minimum") is not None else None,
                "MemAvail_GB": mem_gb,
            })

    # ─────────────────────────────────────────────────────────
    # Export
    # ─────────────────────────────────────────────────────────
    print(f"\n{'='*65}")
    print(f"Exporting to: {args.output}")

    summary_df  = pd.DataFrame(summary_rows)
    detailed_df = pd.DataFrame(detailed_rows)

    with pd.ExcelWriter(args.output, engine="openpyxl") as writer:
        summary_df.to_excel(writer,  sheet_name="Summary",  index=False)
        detailed_df.to_excel(writer, sheet_name="Detailed", index=False)

        for sheet_name in ["Summary", "Detailed"]:
            ws = writer.sheets[sheet_name]
            for col in ws.columns:
                max_len = max((len(str(c.value)) for c in col if c.value), default=10)
                ws.column_dimensions[col[0].column_letter].width = min(max_len + 2, 45)

    # Summary
    total    = len(summary_rows)
    success  = sum(1 for r in summary_rows if r["Status"] == "SUCCESS")
    cpu_only = sum(1 for r in summary_rows if "CPU_ONLY" in r["Status"])
    nodata   = sum(1 for r in summary_rows if r["Status"] == "NO DATA")
    notfound = sum(1 for r in summary_rows if r["Status"] == "NOT FOUND")

    print(f"\nRESULTS:")
    print(summary_df[["VMName","CPU_Avg_%","CPU_Max_%","MemAvail_Avg_GB","Status"]].to_string(index=False))
    print(f"\nTotal:{total}  Full:{success}  CPU-only:{cpu_only}  NoData:{nodata}  NotFound:{notfound}")
    print(f"\n✓ Report saved: {args.output}")

    if cpu_only > 0 or nodata > 0:
        print("""
⚠  Memory NO DATA on Linux VMs — Fix:
   1. Install Azure Monitor Agent (AMA) on each Linux VM
   2. Create a DCR (Data Collection Rule) for Linux guest metrics
   3. Associate the DCR to the VMs
   4. Wait ~15 minutes, then re-run this script
   Run with --debug flag to see exactly which metrics are available per VM.
""")


if __name__ == "__main__":
    main()
