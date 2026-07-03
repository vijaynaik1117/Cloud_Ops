#!/usr/bin/env python3
"""
vm_utilization_report.py
=========================

Production-grade Azure VM CPU & Memory utilization report for the last 3 months.

Reads VMName / SubscriptionId (display name) / ResourceGroup from an .xlsx or .csv,
queries Azure Monitor for each VM, and writes a colour-coded Excel workbook with:

  • Summary sheet  — one row per VM: Avg/Max/Min/P95 for CPU % and Available Memory GB
  • Detail sheet   — hourly data points for every VM (optional, --detail)

Metrics queried (host-level, no agent required)
------------------------------------------------
  Percentage CPU          → CPU %  (Average, Maximum, Minimum aggregations)
  Available Memory Bytes  → RAM available in GB  (Average, Minimum)

Memory % used is derived as:
  ((Total RAM GB  –  Available GB) / Total RAM GB) × 100
Total RAM is fetched once per VM from the VM size definition.

Auth / requirements
--------------------
  pip install azure-identity azure-mgmt-compute azure-mgmt-subscription \
              azure-mgmt-monitor openpyxl

  DefaultAzureCredential is used (az login / Managed Identity / SP env vars).

Exit codes
-----------
  0  All VMs succeeded
  1  Partial failure (some VMs failed)
  2  Total failure (all VMs failed)
  3  Configuration / auth error
"""

import argparse
import logging
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime, timezone, timedelta
from logging.handlers import RotatingFileHandler
from pathlib import Path
from threading import Lock
from typing import Dict, List, Optional, Tuple

try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import (Font, PatternFill, Alignment,
                                  Border, Side, numbers)
    from openpyxl.utils import get_column_letter
    from azure.identity import DefaultAzureCredential
    from azure.mgmt.subscription import SubscriptionClient
    from azure.mgmt.compute import ComputeManagementClient
    from azure.mgmt.monitor import MonitorManagementClient
    from azure.core.exceptions import HttpResponseError, ServiceRequestError
except ImportError as exc:
    print(f"Missing dependency: {exc}\n"
          "Run: pip install azure-identity azure-mgmt-compute "
          "azure-mgmt-subscription azure-mgmt-monitor openpyxl",
          file=sys.stderr)
    sys.exit(3)

# ---------------------------------------------------------------------------
# Constants
# ---------------------------------------------------------------------------

LOOKBACK_DAYS = 90          # 3 months
INTERVAL = "PT1H"           # 1-hour granularity (max retention for 90 days)

# Metrics to pull from Azure Monitor
METRIC_CPU = "Percentage CPU"
METRIC_MEM = "Available Memory Bytes"

AGGREGATIONS = "Average,Maximum,Minimum"

EXIT_SUCCESS = 0
EXIT_PARTIAL = 1
EXIT_TOTAL   = 2
EXIT_CONFIG  = 3

# Excel colour palette
CLR_HEADER_CPU  = "1F4E79"   # dark blue
CLR_HEADER_MEM  = "375623"   # dark green
CLR_HEADER_INFO = "404040"   # dark grey
CLR_ALT_ROW     = "F2F2F2"
CLR_WHITE       = "FFFFFF"
CLR_WARN_HIGH   = "FF9999"   # light red – CPU avg > 80 %
CLR_WARN_MED    = "FFEB9C"   # yellow   – CPU avg > 60 %

logger = logging.getLogger("vm_util_report")


# ---------------------------------------------------------------------------
# Data models
# ---------------------------------------------------------------------------

@dataclass
class VMTask:
    vm_name: str
    subscription_name: str
    resource_group: str

    @property
    def display(self) -> str:
        return f"{self.vm_name} ({self.subscription_name})"


@dataclass
class MetricStats:
    avg: Optional[float] = None
    maximum: Optional[float] = None
    minimum: Optional[float] = None
    p95: Optional[float] = None
    count: int = 0


@dataclass
class HourlyPoint:
    timestamp: str
    cpu_avg: Optional[float]
    cpu_max: Optional[float]
    mem_avail_gb: Optional[float]
    mem_used_pct: Optional[float]


@dataclass
class VMResult:
    task: VMTask
    subscription_id: str = "N/A"
    vm_size: str = "N/A"
    total_ram_gb: Optional[float] = None
    location: str = "N/A"
    cpu: MetricStats = field(default_factory=MetricStats)
    mem_avail_gb: MetricStats = field(default_factory=MetricStats)
    mem_used_pct: MetricStats = field(default_factory=MetricStats)
    hourly: List[HourlyPoint] = field(default_factory=list)
    status: str = "Success"
    error: str = ""

    @property
    def failed(self) -> bool:
        return self.status == "Failed"


# ---------------------------------------------------------------------------
# Logging
# ---------------------------------------------------------------------------

def setup_logging(level: str, log_file: Optional[str]) -> None:
    logger.setLevel(level.upper())
    fmt = logging.Formatter("%(asctime)s [%(levelname)-8s] %(threadName)s %(message)s")
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)
    logger.addHandler(ch)
    if log_file:
        fh = RotatingFileHandler(log_file, maxBytes=5 * 1024 * 1024, backupCount=3)
        fh.setFormatter(fmt)
        logger.addHandler(fh)


# ---------------------------------------------------------------------------
# Input
# ---------------------------------------------------------------------------

def read_vm_list(path: str) -> List[VMTask]:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    rows = []
    if p.suffix.lower() in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        header = [str(h).strip().lower() if h else "" for h in
                  next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
        for raw in ws.iter_rows(min_row=2, values_only=True):
            if all(v is None for v in raw):
                continue
            rows.append(dict(zip(header, raw)))
    elif p.suffix.lower() == ".csv":
        import csv
        with p.open(newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                rows.append({k.strip().lower(): v for k, v in row.items()})
    else:
        raise ValueError(f"Unsupported format: {p.suffix}")

    tasks = []
    for i, r in enumerate(rows, 2):
        vm   = str(r.get("vmname") or "").strip()
        sub  = str(r.get("subscriptionid") or r.get("subscriptionname") or r.get("subscription") or "").strip()
        rg   = str(r.get("resourcegroup") or "").strip()
        if not (vm and sub and rg):
            logger.warning(f"Row {i}: skipping incomplete entry")
            continue
        tasks.append(VMTask(vm_name=vm, subscription_name=sub, resource_group=rg))

    return tasks


# ---------------------------------------------------------------------------
# Subscription map
# ---------------------------------------------------------------------------

def build_sub_map(credential) -> Dict[str, str]:
    """Returns {subscription display name (lower) -> subscription id}."""
    client = SubscriptionClient(credential)
    mapping = {}
    for sub in client.subscriptions.list():
        if sub.display_name and sub.subscription_id:
            mapping[sub.display_name.strip().lower()] = sub.subscription_id
    return mapping


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _percentile(values: List[float], pct: float) -> Optional[float]:
    if not values:
        return None
    sorted_v = sorted(values)
    k = (len(sorted_v) - 1) * pct / 100
    lo, hi = int(k), min(int(k) + 1, len(sorted_v) - 1)
    return sorted_v[lo] + (sorted_v[hi] - sorted_v[lo]) * (k - lo)


def _stats(values: List[float]) -> MetricStats:
    if not values:
        return MetricStats()
    return MetricStats(
        avg=sum(values) / len(values),
        maximum=max(values),
        minimum=min(values),
        p95=_percentile(values, 95),
        count=len(values),
    )


def retry(fn, retries: int, delay: float, label: str):
    for attempt in range(1, retries + 1):
        try:
            return fn()
        except (HttpResponseError, ServiceRequestError) as e:
            if attempt == retries:
                raise
            wait = delay * (2 ** (attempt - 1))
            logger.warning(f"[{label}] attempt {attempt}/{retries} failed: {e}; retry in {wait:.0f}s")
            time.sleep(wait)


def _get_total_ram_gb(compute: ComputeManagementClient, location: str, vm_size: str) -> Optional[float]:
    """Looks up total RAM for a VM size from the SKU list."""
    try:
        for sku in compute.resource_skus.list(filter=f"location eq '{location}'"):
            if sku.name == vm_size and sku.resource_type == "virtualMachines":
                for cap in (sku.capabilities or []):
                    if cap.name == "MemoryGB":
                        return float(cap.value)
    except Exception:
        pass
    return None


# ---------------------------------------------------------------------------
# Per-VM processing
# ---------------------------------------------------------------------------

def process_vm(
    task: VMTask,
    credential,
    sub_map: Dict[str, str],
    retries: int,
    delay: float,
    include_hourly: bool,
    time_range_start: datetime,
    time_range_end: datetime,
) -> VMResult:

    result = VMResult(task=task)

    sub_id = sub_map.get(task.subscription_name.strip().lower())
    if not sub_id:
        result.status = "Failed"
        result.error  = f"Subscription '{task.subscription_name}' not found/accessible"
        logger.error(f"[{task.vm_name}] {result.error}")
        return result

    result.subscription_id = sub_id
    logger.info(f"Processing: {task.vm_name} | sub={task.subscription_name} | rg={task.resource_group}")

    try:
        compute  = ComputeManagementClient(credential, sub_id)
        monitor  = MonitorManagementClient(credential, sub_id)

        # --- VM metadata ---
        vm = retry(
            lambda: compute.virtual_machines.get(task.resource_group, task.vm_name),
            retries, delay, task.vm_name
        )
        result.vm_size  = vm.hardware_profile.vm_size or "Unknown"
        result.location = vm.location or "Unknown"

        # Try to resolve total RAM for memory% calculation
        result.total_ram_gb = _get_total_ram_gb(compute, result.location, result.vm_size)

        # --- Build resource URI ---
        resource_uri = (
            f"/subscriptions/{sub_id}"
            f"/resourceGroups/{task.resource_group}"
            f"/providers/Microsoft.Compute/virtualMachines/{task.vm_name}"
        )

        timespan = (
            f"{time_range_start.strftime('%Y-%m-%dT%H:%M:%SZ')}/"
            f"{time_range_end.strftime('%Y-%m-%dT%H:%M:%SZ')}"
        )

        # --- CPU query ---
        cpu_response = retry(
            lambda: monitor.metrics.list(
                resource_uri=resource_uri,
                timespan=timespan,
                interval=INTERVAL,
                metricnames=METRIC_CPU,
                aggregation=AGGREGATIONS,
            ),
            retries, delay, task.vm_name
        )

        # --- Memory query ---
        mem_response = retry(
            lambda: monitor.metrics.list(
                resource_uri=resource_uri,
                timespan=timespan,
                interval=INTERVAL,
                metricnames=METRIC_MEM,
                aggregation="Average,Minimum",
            ),
            retries, delay, task.vm_name
        )

        # --- Parse CPU ---
        cpu_avg_series, cpu_max_series = [], []
        cpu_ts_map: Dict[str, Tuple[Optional[float], Optional[float]]] = {}

        for metric in (cpu_response.value or []):
            if metric.name.value == METRIC_CPU:
                for ts in (metric.timeseries or []):
                    for dp in (ts.data or []):
                        if dp.time_stamp:
                            ts_key = dp.time_stamp.strftime("%Y-%m-%dT%H:00Z")
                            avg_v = dp.average
                            max_v = dp.maximum
                            if avg_v is not None:
                                cpu_avg_series.append(avg_v)
                            if max_v is not None:
                                cpu_max_series.append(max_v)
                            cpu_ts_map[ts_key] = (avg_v, max_v)

        result.cpu = _stats(cpu_avg_series)

        # --- Parse Memory ---
        mem_avg_series = []
        mem_ts_map: Dict[str, Optional[float]] = {}

        for metric in (mem_response.value or []):
            if metric.name.value == METRIC_MEM:
                for ts in (metric.timeseries or []):
                    for dp in (ts.data or []):
                        if dp.time_stamp and dp.average is not None:
                            ts_key = dp.time_stamp.strftime("%Y-%m-%dT%H:00Z")
                            avail_gb = dp.average / (1024 ** 3)
                            mem_avg_series.append(avail_gb)
                            mem_ts_map[ts_key] = avail_gb

        result.mem_avail_gb = _stats(mem_avg_series)

        # Compute memory used %
        if result.total_ram_gb and mem_avg_series:
            used_pct_series = [
                max(0.0, (result.total_ram_gb - v) / result.total_ram_gb * 100)
                for v in mem_avg_series
            ]
            result.mem_used_pct = _stats(used_pct_series)
        else:
            result.mem_used_pct = MetricStats()

        # --- Hourly detail ---
        if include_hourly:
            all_ts = sorted(set(list(cpu_ts_map.keys()) + list(mem_ts_map.keys())))
            for ts_key in all_ts:
                cpu_avg_v, cpu_max_v = cpu_ts_map.get(ts_key, (None, None))
                mem_v = mem_ts_map.get(ts_key)
                if result.total_ram_gb and mem_v is not None:
                    used_pct = max(0.0, (result.total_ram_gb - mem_v) / result.total_ram_gb * 100)
                else:
                    used_pct = None
                result.hourly.append(HourlyPoint(
                    timestamp=ts_key,
                    cpu_avg=cpu_avg_v,
                    cpu_max=cpu_max_v,
                    mem_avail_gb=mem_v,
                    mem_used_pct=used_pct,
                ))

        logger.info(
            f"[{task.vm_name}] CPU avg={result.cpu.avg:.1f}% max={result.cpu.maximum:.1f}% "
            f"| MemAvail avg={result.mem_avail_gb.avg:.2f}GB "
            f"| DataPoints={result.cpu.count}"
            if result.cpu.avg is not None and result.mem_avail_gb.avg is not None
            else f"[{task.vm_name}] Done (no data points returned)"
        )

    except Exception as exc:
        result.status = "Failed"
        result.error  = str(exc)
        logger.error(f"[{task.vm_name}] FAILED — {exc}")

    return result


# ---------------------------------------------------------------------------
# Excel report builder
# ---------------------------------------------------------------------------

def _header_font(white: bool = True) -> Font:
    return Font(bold=True, color=CLR_WHITE if white else "000000", name="Arial", size=10)


def _cell_font() -> Font:
    return Font(name="Arial", size=10)


def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)


def _thin_border() -> Border:
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)


def _pct(value: Optional[float]) -> str:
    return f"{value:.1f}%" if value is not None else "N/A"


def _gb(value: Optional[float]) -> str:
    return f"{value:.2f}" if value is not None else "N/A"


def _write_summary_sheet(ws, results: List[VMResult]) -> None:
    ws.title = "VM Utilization Summary"
    ws.sheet_view.showGridLines = False

    # ----- title row -----
    ws.merge_cells("A1:P1")
    ws["A1"] = "Azure VM CPU & Memory Utilization — Last 90 Days"
    ws["A1"].font = Font(bold=True, size=13, name="Arial", color=CLR_HEADER_CPU)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ----- generated timestamp -----
    ws["A2"] = f"Generated: {datetime.now().strftime('%Y-%m-%d %H:%M:%S')} (local)"
    ws["A2"].font = Font(italic=True, size=9, name="Arial", color="808080")
    ws.row_dimensions[2].height = 16

    # ----- column headers (row 4) -----
    headers = [
        ("VM Name",            "A", 22, CLR_HEADER_INFO),
        ("Subscription",       "B", 26, CLR_HEADER_INFO),
        ("Resource Group",     "C", 24, CLR_HEADER_INFO),
        ("Location",           "D", 14, CLR_HEADER_INFO),
        ("VM Size",            "E", 18, CLR_HEADER_INFO),
        ("Total RAM (GB)",     "F", 13, CLR_HEADER_INFO),
        ("CPU Avg %",          "G", 12, CLR_HEADER_CPU),
        ("CPU Max %",          "H", 12, CLR_HEADER_CPU),
        ("CPU Min %",          "I", 12, CLR_HEADER_CPU),
        ("CPU P95 %",          "J", 12, CLR_HEADER_CPU),
        ("Mem Avail Avg (GB)", "K", 16, CLR_HEADER_MEM),
        ("Mem Avail Min (GB)", "L", 16, CLR_HEADER_MEM),
        ("Mem Used Avg %",     "M", 15, CLR_HEADER_MEM),
        ("Mem Used Max %",     "N", 15, CLR_HEADER_MEM),
        ("Data Points",        "O", 12, CLR_HEADER_INFO),
        ("Status",             "P", 20, CLR_HEADER_INFO),
    ]

    ws.row_dimensions[4].height = 30
    for label, col, width, color in headers:
        cell = ws[f"{col}4"]
        cell.value = label
        cell.font  = _header_font()
        cell.fill  = _fill(color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = _thin_border()
        ws.column_dimensions[col].width = width

    # ----- data rows (start row 5) -----
    for row_idx, r in enumerate(results, start=5):
        alt = (row_idx % 2 == 0)
        bg  = CLR_ALT_ROW if alt else CLR_WHITE

        values = [
            r.task.vm_name,
            r.task.subscription_name,
            r.task.resource_group,
            r.location,
            r.vm_size,
            f"{r.total_ram_gb:.0f}" if r.total_ram_gb else "N/A",
            _pct(r.cpu.avg),
            _pct(r.cpu.maximum),
            _pct(r.cpu.minimum),
            _pct(r.cpu.p95),
            _gb(r.mem_avail_gb.avg),
            _gb(r.mem_avail_gb.minimum),
            _pct(r.mem_used_pct.avg),
            _pct(r.mem_used_pct.maximum),
            str(r.cpu.count) if r.cpu.count else "0",
            r.status if not r.failed else f"Failed: {r.error[:60]}",
        ]

        cols = [c for _, c, _, _ in headers]
        for col_letter, value in zip(cols, values):
            cell = ws[f"{col_letter}{row_idx}"]
            cell.value     = value
            cell.font      = _cell_font()
            cell.fill      = _fill(bg)
            cell.alignment = Alignment(vertical="center")
            cell.border    = _thin_border()

        # Highlight CPU avg column based on threshold
        cpu_avg_cell = ws[f"G{row_idx}"]
        if r.cpu.avg is not None:
            if r.cpu.avg >= 80:
                cpu_avg_cell.fill = _fill(CLR_WARN_HIGH)
            elif r.cpu.avg >= 60:
                cpu_avg_cell.fill = _fill(CLR_WARN_MED)

        ws.row_dimensions[row_idx].height = 18

    # Freeze panes below header
    ws.freeze_panes = "A5"

    # Legend below data
    legend_row = len(results) + 7
    ws[f"A{legend_row}"] = "Legend:"
    ws[f"A{legend_row}"].font = Font(bold=True, name="Arial", size=9)
    ws[f"B{legend_row}"] = "CPU Avg ≥ 80%"
    ws[f"B{legend_row}"].fill = _fill(CLR_WARN_HIGH)
    ws[f"B{legend_row}"].font = Font(name="Arial", size=9)
    ws[f"C{legend_row}"] = "CPU Avg 60–79%"
    ws[f"C{legend_row}"].fill = _fill(CLR_WARN_MED)
    ws[f"C{legend_row}"].font = Font(name="Arial", size=9)


def _write_detail_sheet(ws, results: List[VMResult]) -> None:
    ws.title = "Hourly Detail"
    ws.sheet_view.showGridLines = False

    headers = [
        ("VM Name",        "A", 22),
        ("Subscription",   "B", 26),
        ("Timestamp (UTC)","C", 20),
        ("CPU Avg %",      "D", 14),
        ("CPU Max %",      "E", 14),
        ("Mem Avail (GB)", "F", 16),
        ("Mem Used %",     "G", 14),
    ]

    ws.row_dimensions[1].height = 28
    for label, col, width in headers:
        cell = ws[f"{col}1"]
        cell.value     = label
        cell.font      = _header_font()
        cell.fill      = _fill(CLR_HEADER_INFO)
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border    = _thin_border()
        ws.column_dimensions[col].width = width

    row = 2
    for r in results:
        for pt in r.hourly:
            alt = (row % 2 == 0)
            bg  = CLR_ALT_ROW if alt else CLR_WHITE
            for col_letter, value in zip(
                ["A", "B", "C", "D", "E", "F", "G"],
                [
                    r.task.vm_name,
                    r.task.subscription_name,
                    pt.timestamp,
                    _pct(pt.cpu_avg),
                    _pct(pt.cpu_max),
                    _gb(pt.mem_avail_gb),
                    _pct(pt.mem_used_pct),
                ]
            ):
                cell = ws[f"{col_letter}{row}"]
                cell.value     = value
                cell.font      = _cell_font()
                cell.fill      = _fill(bg)
                cell.alignment = Alignment(vertical="center")
                cell.border    = _thin_border()
            ws.row_dimensions[row].height = 16
            row += 1

    ws.freeze_panes = "A2"


def write_excel_report(results: List[VMResult], output_path: str, include_detail: bool) -> None:
    wb = Workbook()
    summary_ws = wb.active
    _write_summary_sheet(summary_ws, results)

    if include_detail:
        detail_ws = wb.create_sheet()
        _write_detail_sheet(detail_ws, results)

    wb.save(output_path)
    logger.info(f"Excel report saved: {output_path}")


# ---------------------------------------------------------------------------
# CLI / main
# ---------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Fetch Azure VM CPU & Memory utilization for the last 3 months."
    )
    parser.add_argument("--input",   required=True,  help="vm_list.xlsx or .csv")
    parser.add_argument("--output",  default=None,   help="Output .xlsx path (default: VM_Utilization_<date>.xlsx)")
    parser.add_argument("--workers", type=int, default=5, help="Parallel threads (default: 5)")
    parser.add_argument("--retries", type=int, default=3, help="Azure API retries (default: 3)")
    parser.add_argument("--retry-delay", type=float, default=5.0, help="Base retry delay seconds (default: 5)")
    parser.add_argument("--detail",  action="store_true", help="Include hourly detail sheet in report")
    parser.add_argument("--days",    type=int, default=LOOKBACK_DAYS, help="Look-back days (default: 90)")
    parser.add_argument("--log-file",  default=None, help="Optional rotating log file")
    parser.add_argument("--log-level", default="INFO",
                        choices=["DEBUG", "INFO", "WARNING", "ERROR"])
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    setup_logging(args.log_level, args.log_file)

    try:
        vm_tasks = read_vm_list(args.input)
    except Exception as e:
        logger.critical(f"Cannot read input file: {e}")
        sys.exit(EXIT_CONFIG)

    if not vm_tasks:
        logger.critical("No valid VM entries in input file.")
        sys.exit(EXIT_CONFIG)

    logger.info(f"Loaded {len(vm_tasks)} VM(s) from {args.input}")

    try:
        credential = DefaultAzureCredential()
        sub_map    = build_sub_map(credential)
        logger.info(f"Resolved {len(sub_map)} accessible subscription(s)")
    except Exception as e:
        logger.critical(f"Authentication/subscription lookup failed: {e}")
        sys.exit(EXIT_CONFIG)

    now   = datetime.now(timezone.utc)
    start = now - timedelta(days=args.days)
    logger.info(f"Query window: {start.strftime('%Y-%m-%d')} → {now.strftime('%Y-%m-%d')} ({args.days} days)")

    results: List[VMResult] = []
    lock = Lock()

    with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="util") as executor:
        futures = {
            executor.submit(
                process_vm,
                task, credential, sub_map,
                args.retries, args.retry_delay,
                args.detail, start, now,
            ): task
            for task in vm_tasks
        }
        for future in as_completed(futures):
            task = futures[future]
            try:
                res = future.result()
            except Exception as e:
                logger.error(f"[{task.vm_name}] Worker crashed: {e}")
                res = VMResult(task=task, status="Failed", error=str(e))
            with lock:
                results.append(res)

    # Sort by subscription then VM name for consistent output
    results.sort(key=lambda r: (r.task.subscription_name.lower(), r.task.vm_name.lower()))

    date_tag    = datetime.now().strftime("%d_%m_%Y_%H%M")
    output_path = args.output or f"VM_Utilization_{date_tag}.xlsx"
    write_excel_report(results, output_path, include_detail=args.detail)

    failed    = sum(1 for r in results if r.failed)
    succeeded = len(results) - failed
    logger.info(f"Done: {succeeded} succeeded, {failed} failed (total {len(results)})")

    if   failed == 0:            sys.exit(EXIT_SUCCESS)
    elif succeeded > 0:          sys.exit(EXIT_PARTIAL)
    else:                        sys.exit(EXIT_TOTAL)


if __name__ == "__main__":
    main()
