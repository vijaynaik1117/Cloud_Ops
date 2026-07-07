#!/usr/bin/env python3
"""
os_disk_snapshot.py
====================

Production-grade Azure VM OS-Disk full snapshot tool.

Reads VMName / SubscriptionName (display name) / ResourceGroup from an
.xlsx or .csv file, resolves each subscription by its human-readable name,
fetches the OS disk, applies the correct snapshot SKU mapping, and creates
a FULL (non-incremental) snapshot of every VM's OS disk.

Snapshot naming convention (matches PowerShell standard):
    {VMName}_OSDisk_Snapshot_{dd_MM_YYYY_HH_MM}

SKU mapping (exactly as per original PowerShell script):
    Premium_ZRS     → Premium_LRS
    StandardSSD_ZRS → Standard_ZRS
    StandardSSD_LRS → Standard_LRS
    Premium_LRS     → Premium_LRS
    Standard_LRS    → Standard_LRS
    <default>       → Standard_LRS

Features
---------
  * Subscription resolution by display NAME at startup (not GUID)
  * Parallel processing via ThreadPoolExecutor (--workers)
  * Exponential-backoff retry on transient Azure API errors (--retries)
  * --dry-run mode — validates everything but skips the actual API PUT
  * Checkpoint / resume — re-run skips already completed VMs (--resume)
  * Colour-coded Excel report + rotating log file
  * CI/CD exit codes: 0=all OK, 1=partial fail, 2=all fail, 3=config error

Authentication
---------------
  DefaultAzureCredential — works with:
    • az login (developer workstation)
    • Managed Identity (Azure VM / DevOps agent / Automation account)
    • Service principal env vars:
        AZURE_CLIENT_ID  AZURE_CLIENT_SECRET  AZURE_TENANT_ID

Requirements
-------------
  pip install azure-identity azure-mgmt-compute azure-mgmt-subscription openpyxl

Usage
------
  python os_disk_snapshot.py --input vm_list.xlsx
  python os_disk_snapshot.py --input vm_list.xlsx --dry-run
  python os_disk_snapshot.py --input vm_list.xlsx --workers 8 --resume
  python os_disk_snapshot.py --input vm_list.xlsx --log-level DEBUG --log-file snap.log
"""

import argparse
import csv
import json
import logging
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, field
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from threading import Lock
from typing import Dict, List, Optional

# ── dependency guard ────────────────────────────────────────────────────────
try:
    import openpyxl
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from azure.identity import DefaultAzureCredential
    from azure.mgmt.subscription import SubscriptionClient
    from azure.mgmt.compute import ComputeManagementClient
    from azure.mgmt.compute.models import Snapshot, SnapshotSku, CreationData
    from azure.core.exceptions import HttpResponseError, ServiceRequestError, ResourceNotFoundError
except ImportError as _exc:
    print(
        f"Missing dependency: {_exc}\n"
        "Run: pip install azure-identity azure-mgmt-compute azure-mgmt-subscription openpyxl",
        file=sys.stderr,
    )
    sys.exit(3)

# ── constants ────────────────────────────────────────────────────────────────

# Exact SKU mapping from the PowerShell script
SNAPSHOT_SKU_MAP: Dict[str, str] = {
    "Premium_ZRS":     "Premium_LRS",
    "StandardSSD_ZRS": "Standard_ZRS",
    "StandardSSD_LRS": "Standard_LRS",
    "Premium_LRS":     "Premium_LRS",
    "Standard_LRS":    "Standard_LRS",
}
DEFAULT_SNAPSHOT_SKU = "Standard_LRS"

EXIT_OK      = 0
EXIT_PARTIAL = 1
EXIT_FAIL    = 2
EXIT_CONFIG  = 3

RETRYABLE = (HttpResponseError, ServiceRequestError, ResourceNotFoundError)

# Excel colour constants
C_DARK_BLUE  = "1F4E79"
C_MID_BLUE   = "2E75B6"
C_GREEN      = "375623"
C_GREY       = "404040"
C_ALT        = "EBF3FB"
C_WHITE      = "FFFFFF"
C_SUCCESS    = "E2EFDA"   # light green fill
C_FAIL       = "FCE4D6"   # light red fill
C_DRY        = "FFF2CC"   # light yellow fill
C_SKIP       = "F2F2F2"   # grey fill

logger = logging.getLogger("os_disk_snapshot")


# ── data models ─────────────────────────────────────────────────────────────

@dataclass
class VMTask:
    vm_name: str
    subscription_name: str
    resource_group: str

    @property
    def key(self) -> str:
        """Unique key for checkpoint tracking."""
        return f"{self.subscription_name}|{self.resource_group}|{self.vm_name}".lower()


@dataclass
class SnapResult:
    vm_name: str            = ""
    subscription_name: str  = ""
    subscription_id: str    = "N/A"
    resource_group: str     = ""
    location: str           = "N/A"
    os_disk_name: str       = "N/A"
    os_disk_sku: str        = "N/A"
    snapshot_name: str      = "N/A"
    snapshot_sku: str       = "N/A"
    snapshot_type: str      = "Full"
    status: str             = "Success"
    message: str            = ""
    timestamp: str          = ""

    @property
    def failed(self) -> bool:
        return self.status == "Failed"


# ── logging ──────────────────────────────────────────────────────────────────

def setup_logging(level: str, log_file: Optional[str]) -> None:
    logger.setLevel(level.upper())
    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)-8s] [%(threadName)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )
    ch = logging.StreamHandler(sys.stdout)
    ch.setFormatter(fmt)
    logger.addHandler(ch)
    if log_file:
        fh = RotatingFileHandler(log_file, maxBytes=5 * 1024 * 1024, backupCount=5)
        fh.setFormatter(fmt)
        logger.addHandler(fh)


# ── input reader ─────────────────────────────────────────────────────────────

def read_vm_list(path: str) -> List[VMTask]:
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    raw_rows: List[Dict] = []

    if p.suffix.lower() in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        header = [
            str(h).strip().lower() if h else ""
            for h in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        ]
        for raw in ws.iter_rows(min_row=2, values_only=True):
            if all(v is None for v in raw):
                continue
            raw_rows.append(dict(zip(header, raw)))
    elif p.suffix.lower() == ".csv":
        with p.open(newline="", encoding="utf-8-sig") as f:
            for row in csv.DictReader(f):
                raw_rows.append({k.strip().lower(): v for k, v in row.items()})
    else:
        raise ValueError(f"Unsupported input format: {p.suffix}. Use .xlsx or .csv")

    tasks: List[VMTask] = []
    for i, row in enumerate(raw_rows, start=2):
        # Accept both 'subscriptionid' and 'subscriptionname' column headers
        vm  = str(row.get("vmname") or "").strip()
        sub = str(
            row.get("subscriptionname") or
            row.get("subscriptionid") or
            row.get("subscription") or ""
        ).strip()
        rg  = str(row.get("resourcegroup") or "").strip()

        if not (vm and sub and rg):
            logger.warning(f"Row {i}: skipping — missing VMName / Subscription / ResourceGroup")
            continue
        tasks.append(VMTask(vm_name=vm, subscription_name=sub, resource_group=rg))

    return tasks


# ── subscription resolver ────────────────────────────────────────────────────

def build_sub_map(credential) -> Dict[str, str]:
    """Returns {display_name_lower → subscription_id}."""
    client  = SubscriptionClient(credential)
    mapping: Dict[str, str] = {}
    for sub in client.subscriptions.list():
        if sub.display_name and sub.subscription_id:
            mapping[sub.display_name.strip().lower()] = sub.subscription_id
    logger.info(f"Resolved {len(mapping)} subscription(s) accessible to this identity")
    return mapping


# ── checkpoint ───────────────────────────────────────────────────────────────

class Checkpoint:
    def __init__(self, path: str) -> None:
        self._path      = Path(path)
        self._lock      = Lock()
        self._completed: set = set()
        self._load()

    def _load(self) -> None:
        if self._path.exists():
            try:
                data = json.loads(self._path.read_text())
                self._completed = set(data.get("completed", []))
                logger.info(
                    f"Checkpoint loaded: {len(self._completed)} VM(s) already done — "
                    "use --resume to skip them"
                )
            except (json.JSONDecodeError, OSError) as e:
                logger.warning(f"Could not read checkpoint: {e} — starting fresh")

    def is_done(self, key: str) -> bool:
        with self._lock:
            return key in self._completed

    def mark_done(self, key: str) -> None:
        with self._lock:
            self._completed.add(key)
            try:
                self._path.write_text(
                    json.dumps({"completed": sorted(self._completed)}, indent=2)
                )
            except OSError as e:
                logger.warning(f"Could not persist checkpoint: {e}")


# ── retry helper ─────────────────────────────────────────────────────────────

def retry_call(fn, retries: int, base_delay: float, label: str):
    for attempt in range(1, retries + 1):
        try:
            return fn()
        except RETRYABLE as exc:
            if attempt == retries:
                raise
            wait = base_delay * (2 ** (attempt - 1))
            logger.warning(
                f"[{label}] attempt {attempt}/{retries} failed ({type(exc).__name__}: {exc}); "
                f"retrying in {wait:.0f}s"
            )
            time.sleep(wait)


# ── per-VM snapshot logic ────────────────────────────────────────────────────

def process_vm(
    task: VMTask,
    credential,
    sub_map: Dict[str, str],
    dry_run: bool,
    retries: int,
    base_delay: float,
    checkpoint: Optional[Checkpoint],
    date_suffix: str,
) -> SnapResult:

    res = SnapResult(
        vm_name           = task.vm_name,
        subscription_name = task.subscription_name,
        resource_group    = task.resource_group,
        timestamp         = datetime.now().isoformat(timespec="seconds"),
    )

    # ── checkpoint check ────────────────────────────────────────────────────
    if checkpoint and checkpoint.is_done(task.key):
        logger.info(f"[{task.vm_name}] ⏭  SKIP — already completed (checkpoint)")
        res.status  = "Skipped"
        res.message = "Completed in a previous run"
        return res

    # ── subscription lookup ──────────────────────────────────────────────────
    sub_id = sub_map.get(task.subscription_name.strip().lower())
    if not sub_id:
        msg = f"Subscription '{task.subscription_name}' not found or not accessible"
        logger.error(f"[{task.vm_name}] ✖  {msg}")
        res.status  = "Failed"
        res.message = msg
        return res

    res.subscription_id = sub_id

    try:
        compute = ComputeManagementClient(credential, sub_id)

        # ── fetch VM ─────────────────────────────────────────────────────────
        logger.info(
            f"[{task.vm_name}] → sub='{task.subscription_name}' "
            f"rg='{task.resource_group}'"
        )
        vm = retry_call(
            lambda: compute.virtual_machines.get(task.resource_group, task.vm_name),
            retries, base_delay, task.vm_name,
        )
        res.location = vm.location or "N/A"

        # ── OS disk name ──────────────────────────────────────────────────────
        os_disk_name = (
            vm.storage_profile.os_disk.name
            if vm.storage_profile and vm.storage_profile.os_disk
            else None
        )
        if not os_disk_name:
            raise ValueError("OS Disk not found on VM")

        res.os_disk_name = os_disk_name

        # ── fetch disk object (SKU) ───────────────────────────────────────────
        disk = retry_call(
            lambda: compute.disks.get(task.resource_group, os_disk_name),
            retries, base_delay, task.vm_name,
        )

        # disk.sku.name may be a plain str or an SDK enum depending on installed SDK version
        _raw_sku         = disk.sku.name if disk.sku and disk.sku.name else "Unknown"
        os_disk_sku      = _raw_sku.value if hasattr(_raw_sku, "value") else str(_raw_sku)
        res.os_disk_sku  = os_disk_sku

        logger.info(f"[{task.vm_name}] ✔  OS Disk: {os_disk_name} (SKU: {os_disk_sku})")

        # ── SKU mapping (matches PowerShell switch exactly) ───────────────────
        snapshot_sku     = SNAPSHOT_SKU_MAP.get(os_disk_sku, DEFAULT_SNAPSHOT_SKU)
        res.snapshot_sku = snapshot_sku

        logger.info(f"[{task.vm_name}] 📌  Snapshot SKU Selected: {snapshot_sku}")

        # ── snapshot name (standard format) ──────────────────────────────────
        snapshot_name     = f"{task.vm_name}_OSDisk_Snapshot_{date_suffix}"
        res.snapshot_name = snapshot_name

        logger.info(f"[{task.vm_name}] 🔵  Snapshot Name: {snapshot_name}")

        # ── dry-run exit ──────────────────────────────────────────────────────
        if dry_run:
            logger.info(
                f"[{task.vm_name}] [DRY-RUN] Would create FULL snapshot '{snapshot_name}' "
                f"(SKU: {snapshot_sku}) from disk '{os_disk_name}'"
            )
            res.status  = "DryRun"
            res.message = "No snapshot created (dry-run mode)"
            return res

        # ── create FULL snapshot ──────────────────────────────────────────────
        snapshot_params = Snapshot(
            location      = disk.location,
            incremental   = False,               # FULL copy
            sku           = SnapshotSku(name=snapshot_sku),
            creation_data = CreationData(
                create_option      = "Copy",
                source_resource_id = disk.id,
            ),
        )

        def _create():
            poller = compute.snapshots.begin_create_or_update(
                task.resource_group, snapshot_name, snapshot_params
            )
            return poller.result()

        retry_call(_create, retries, base_delay, task.vm_name)

        res.status  = "Success"
        res.message = f"Full snapshot created successfully"
        logger.info(
            f"[{task.vm_name}] ✅  Full snapshot created: {snapshot_name} "
            f"(SKU: {snapshot_sku})"
        )

        if checkpoint:
            checkpoint.mark_done(task.key)

    except Exception as exc:  # top-level per-VM safety net
        res.status  = "Failed"
        res.message = str(exc)
        res.timestamp = datetime.now().isoformat(timespec="seconds")
        logger.error(f"[{task.vm_name}] ✖  FAILED — {exc}")

    return res


# ── Excel report ─────────────────────────────────────────────────────────────

def _fill(hex_color: str) -> PatternFill:
    return PatternFill("solid", start_color=hex_color, fgColor=hex_color)


def _border() -> Border:
    s = Side(style="thin", color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)


def _hdr_font(color: str = C_WHITE) -> Font:
    return Font(bold=True, name="Arial", size=10, color=color)


def _cell_font() -> Font:
    return Font(name="Arial", size=10)


def write_excel_report(results: List[SnapResult], output_path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Snapshot Report"
    ws.sheet_view.showGridLines = False

    # ── title ────────────────────────────────────────────────────────────────
    ws.merge_cells("A1:L1")
    ws["A1"] = f"Azure VM OS-Disk Full Snapshot Report  —  {datetime.now().strftime('%Y-%m-%d %H:%M:%S')}"
    ws["A1"].font      = Font(bold=True, size=13, name="Arial", color=C_DARK_BLUE)
    ws["A1"].alignment = Alignment(horizontal="center", vertical="center")
    ws.row_dimensions[1].height = 28

    # ── summary counts (row 2) ───────────────────────────────────────────────
    total    = len(results)
    success  = sum(1 for r in results if r.status == "Success")
    failed   = sum(1 for r in results if r.failed)
    dry_run  = sum(1 for r in results if r.status == "DryRun")
    skipped  = sum(1 for r in results if r.status == "Skipped")

    ws["A2"] = (
        f"Total: {total}   ✅ Success: {success}   "
        f"✖ Failed: {failed}   🔵 DryRun: {dry_run}   ⏭ Skipped: {skipped}"
    )
    ws["A2"].font      = Font(italic=True, size=10, name="Arial", color="606060")
    ws.row_dimensions[2].height = 18

    # ── column headers (row 4) ───────────────────────────────────────────────
    col_defs = [
        ("#",               "A",  4,  C_GREY),
        ("VM Name",         "B",  22, C_DARK_BLUE),
        ("Subscription",    "C",  26, C_DARK_BLUE),
        ("Resource Group",  "D",  24, C_DARK_BLUE),
        ("Location",        "E",  14, C_DARK_BLUE),
        ("OS Disk",         "F",  28, C_MID_BLUE),
        ("OS Disk SKU",     "G",  16, C_MID_BLUE),
        ("Snapshot Name",   "H",  38, C_MID_BLUE),
        ("Snapshot SKU",    "I",  14, C_MID_BLUE),
        ("Type",            "J",  10, C_MID_BLUE),
        ("Status",          "K",  14, C_DARK_BLUE),
        ("Message / Timestamp", "L", 36, C_DARK_BLUE),
    ]

    ws.row_dimensions[4].height = 30
    for label, col, width, color in col_defs:
        cell = ws[f"{col}4"]
        cell.value     = label
        cell.font      = _hdr_font()
        cell.fill      = _fill(color)
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border    = _border()
        ws.column_dimensions[col].width = width

    # ── data rows ─────────────────────────────────────────────────────────────
    STATUS_FILL = {
        "Success": C_SUCCESS,
        "Failed":  C_FAIL,
        "DryRun":  C_DRY,
        "Skipped": C_SKIP,
    }

    for row_idx, r in enumerate(results, start=5):
        bg = STATUS_FILL.get(r.status, C_ALT if row_idx % 2 == 0 else C_WHITE)
        msg = r.message if r.failed else r.timestamp

        row_values = [
            row_idx - 4,
            r.vm_name,
            r.subscription_name,
            r.resource_group,
            r.location,
            r.os_disk_name,
            r.os_disk_sku,
            r.snapshot_name,
            r.snapshot_sku,
            r.snapshot_type,
            r.status,
            msg,
        ]
        cols = [c for _, c, _, _ in col_defs]

        for col_letter, value in zip(cols, row_values):
            cell           = ws[f"{col_letter}{row_idx}"]
            cell.value     = value
            cell.font      = _cell_font()
            cell.fill      = _fill(bg)
            cell.alignment = Alignment(vertical="center")
            cell.border    = _border()

        # Bold VM name and status columns
        ws[f"B{row_idx}"].font = Font(name="Arial", size=10, bold=True)
        ws[f"K{row_idx}"].font = Font(
            name="Arial", size=10, bold=True,
            color=("375623" if r.status == "Success"
                   else "C00000" if r.failed
                   else "7F6000"),
        )
        ws.row_dimensions[row_idx].height = 18

    ws.freeze_panes = "A5"

    # ── legend ────────────────────────────────────────────────────────────────
    legend_row = len(results) + 7
    ws[f"A{legend_row}"] = "Legend:"
    ws[f"A{legend_row}"].font = Font(bold=True, name="Arial", size=9)

    legend_items = [
        ("B", C_SUCCESS, "Success"),
        ("C", C_FAIL,    "Failed"),
        ("D", C_DRY,     "DryRun"),
        ("E", C_SKIP,    "Skipped"),
    ]
    for col, bg, label in legend_items:
        cell       = ws[f"{col}{legend_row}"]
        cell.value = label
        cell.fill  = _fill(bg)
        cell.font  = Font(name="Arial", size=9, bold=True)
        cell.alignment = Alignment(horizontal="center")

    wb.save(output_path)
    logger.info(f"✅  Excel report saved: {output_path}")


# ── CSV report (lightweight alternative) ─────────────────────────────────────

REPORT_COLS = [
    "VMName", "SubscriptionName", "SubscriptionId", "ResourceGroup",
    "Location", "OSDiskName", "OSDiskSKU", "SnapshotName",
    "SnapshotSKU", "SnapshotType", "Status", "Message", "Timestamp",
]

def write_csv_report(results: List[SnapResult], output_path: str) -> None:
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=REPORT_COLS)
        w.writeheader()
        for r in results:
            w.writerow({
                "VMName":           r.vm_name,
                "SubscriptionName": r.subscription_name,
                "SubscriptionId":   r.subscription_id,
                "ResourceGroup":    r.resource_group,
                "Location":         r.location,
                "OSDiskName":       r.os_disk_name,
                "OSDiskSKU":        r.os_disk_sku,
                "SnapshotName":     r.snapshot_name,
                "SnapshotSKU":      r.snapshot_sku,
                "SnapshotType":     r.snapshot_type,
                "Status":           r.status,
                "Message":          r.message,
                "Timestamp":        r.timestamp,
            })
    logger.info(f"✅  CSV report saved: {output_path}")


# ── CLI ───────────────────────────────────────────────────────────────────────

def parse_args() -> argparse.Namespace:
    p = argparse.ArgumentParser(
        description="Create FULL OS-Disk snapshots for VMs listed in vm_list.xlsx / .csv"
    )
    p.add_argument("--input",    required=True,
                   help="Input file: vm_list.xlsx or .csv (columns: VMName, SubscriptionName, ResourceGroup)")
    p.add_argument("--output",   default=None,
                   help="Output Excel report path (default: Snapshot_Report_<timestamp>.xlsx)")
    p.add_argument("--workers",  type=int,   default=5,
                   help="Parallel worker threads (default: 5)")
    p.add_argument("--retries",  type=int,   default=3,
                   help="Azure API retry attempts per call (default: 3)")
    p.add_argument("--retry-delay", type=float, default=5.0,
                   help="Base retry delay in seconds, doubles each attempt (default: 5)")
    p.add_argument("--dry-run",  action="store_true",
                   help="Validate and log everything but do NOT create any snapshots")
    p.add_argument("--resume",   action="store_true",
                   help="Skip VMs already completed (reads checkpoint file)")
    p.add_argument("--checkpoint-file", default="snapshot_checkpoint.json",
                   help="Checkpoint file path (default: snapshot_checkpoint.json)")
    p.add_argument("--log-file",  default=None,
                   help="Optional rotating log file path")
    p.add_argument("--log-level", default="INFO",
                   choices=["DEBUG", "INFO", "WARNING", "ERROR"],
                   help="Logging verbosity (default: INFO)")
    return p.parse_args()


def main() -> None:
    args = parse_args()
    setup_logging(args.log_level, args.log_file)

    if args.dry_run:
        logger.info("=" * 60)
        logger.info("DRY-RUN MODE — no snapshots will be created")
        logger.info("=" * 60)

    # ── read input ────────────────────────────────────────────────────────────
    try:
        vm_tasks = read_vm_list(args.input)
    except Exception as exc:
        logger.critical(f"Cannot read input file '{args.input}': {exc}")
        sys.exit(EXIT_CONFIG)

    if not vm_tasks:
        logger.critical("No valid VM entries found in input file.")
        sys.exit(EXIT_CONFIG)

    logger.info(
        f"Loaded {len(vm_tasks)} VM(s) from {args.input} "
        f"({len(set(t.subscription_name for t in vm_tasks))} subscription(s))"
    )

    # ── authenticate & resolve subscriptions ──────────────────────────────────
    try:
        credential = DefaultAzureCredential()
        sub_map    = build_sub_map(credential)
    except Exception as exc:
        logger.critical(f"Authentication / subscription lookup failed: {exc}")
        sys.exit(EXIT_CONFIG)

    # ── warn if any subscription names are unresolvable ───────────────────────
    for task in vm_tasks:
        if task.subscription_name.strip().lower() not in sub_map:
            logger.warning(
                f"Subscription '{task.subscription_name}' not found in accessible subscriptions "
                f"— VM '{task.vm_name}' will fail"
            )

    # ── checkpoint ────────────────────────────────────────────────────────────
    checkpoint  = Checkpoint(args.checkpoint_file) if args.resume else None
    date_suffix = datetime.now().strftime("%d_%m_%Y_%H_%M")

    # ── parallel execution ────────────────────────────────────────────────────
    results: List[SnapResult] = []
    lock = Lock()

    with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="snap") as executor:
        future_map = {
            executor.submit(
                process_vm,
                task, credential, sub_map, args.dry_run,
                args.retries, args.retry_delay, checkpoint, date_suffix,
            ): task
            for task in vm_tasks
        }
        for future in as_completed(future_map):
            task = future_map[future]
            try:
                result = future.result()
            except Exception as exc:
                logger.error(f"[{task.vm_name}] Worker thread crashed: {exc}")
                result = SnapResult(
                    vm_name=task.vm_name, subscription_name=task.subscription_name,
                    resource_group=task.resource_group, status="Failed",
                    message=f"Unhandled exception: {exc}",
                    timestamp=datetime.now().isoformat(timespec="seconds"),
                )
            with lock:
                results.append(result)

    # Sort by subscription → VM name for consistent ordering
    results.sort(key=lambda r: (r.subscription_name.lower(), r.vm_name.lower()))

    # ── write reports ─────────────────────────────────────────────────────────
    timestamp   = datetime.now().strftime("%d_%m_%Y_%H%M")
    excel_path  = args.output or f"Snapshot_Report_{timestamp}.xlsx"
    write_excel_report(results, excel_path)

    # Also write CSV alongside Excel
    csv_path = excel_path.replace(".xlsx", ".csv")
    write_csv_report(results, csv_path)

    # ── final summary ─────────────────────────────────────────────────────────
    total   = len(results)
    success = sum(1 for r in results if r.status == "Success")
    failed  = sum(1 for r in results if r.failed)
    dry     = sum(1 for r in results if r.status == "DryRun")
    skipped = sum(1 for r in results if r.status == "Skipped")

    logger.info("─" * 60)
    logger.info(f"Run complete: {total} VMs processed")
    logger.info(f"  ✅  Success : {success}")
    logger.info(f"  ✖   Failed  : {failed}")
    logger.info(f"  🔵  Dry-run : {dry}")
    logger.info(f"  ⏭   Skipped : {skipped}")
    logger.info(f"Report: {excel_path}")
    logger.info("─" * 60)

    if   failed == 0:     sys.exit(EXIT_OK)
    elif success > 0:     sys.exit(EXIT_PARTIAL)
    else:                 sys.exit(EXIT_FAIL)


if __name__ == "__main__":
    main()
