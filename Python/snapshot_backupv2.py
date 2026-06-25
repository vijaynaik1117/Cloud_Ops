#!/usr/bin/env python3
"""
snapshot_backup.py
===================

Production-grade Azure VM OS-Disk snapshot tool.

Reads a VM inventory (VMName, SubscriptionId/Name, ResourceGroup) from an
.xlsx or .csv file, resolves each subscription by its human-readable name,
and creates a FULL snapshot of every VM's OS disk. The snapshot SKU is
auto-mapped from the source disk SKU.

Key features
-------------
  * Subscription resolution by NAME (not GUID) via a startup-built lookup map
  * Parallel processing (ThreadPoolExecutor) with configurable worker count
  * Retry with exponential backoff for transient Azure API errors
  * --dry-run mode (no snapshots are actually created)
  * Checkpoint / resume support so a re-run skips already-completed VMs
  * CI/CD-friendly exit codes (0 = all success, 1 = partial failure,
    2 = total failure, 3 = configuration / startup error)
  * Structured CSV report + rotating log file

Authentication
---------------
Uses azure.identity.DefaultAzureCredential, so it transparently supports:
  * `az login` (developer/interactive use)
  * Managed Identity (when run on an Azure VM / Automation / DevOps agent)
  * Service principal via env vars: AZURE_CLIENT_ID, AZURE_CLIENT_SECRET,
    AZURE_TENANT_ID  (recommended for CI/CD pipelines)

Requirements
-------------
    pip install azure-identity azure-mgmt-compute azure-mgmt-subscription openpyxl

Usage
------
    python snapshot_backup.py --input vm_list.xlsx
    python snapshot_backup.py --input vm_list.xlsx --dry-run
    python snapshot_backup.py --input vm_list.xlsx --workers 8 --resume
    python snapshot_backup.py --input vm_list.xlsx --output report.csv --log-file run.log
"""

import argparse
import csv
import json
import logging
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass, asdict, field
from datetime import datetime
from logging.handlers import RotatingFileHandler
from pathlib import Path
from threading import Lock
from typing import Dict, List, Optional

try:
    from azure.identity import DefaultAzureCredential
    from azure.mgmt.subscription import SubscriptionClient
    from azure.mgmt.compute import ComputeManagementClient
    from azure.core.exceptions import HttpResponseError, ResourceNotFoundError, ServiceRequestError
except ImportError as exc:  # pragma: no cover
    print(f"Missing dependency: {exc}\n"
          f"Run: pip install azure-identity azure-mgmt-compute azure-mgmt-subscription openpyxl",
          file=sys.stderr)
    sys.exit(3)

import openpyxl

# --------------------------------------------------------------------------
# Constants
# --------------------------------------------------------------------------

# Mirrors the SKU mapping from the original PowerShell script.
SNAPSHOT_SKU_MAP = {
    "Premium_ZRS": "Premium_LRS",
    "StandardSSD_ZRS": "Standard_ZRS",
    "StandardSSD_LRS": "Standard_LRS",
    "Premium_LRS": "Premium_LRS",
    "Standard_LRS": "Standard_LRS",
}
DEFAULT_SNAPSHOT_SKU = "Standard_LRS"

EXIT_SUCCESS = 0
EXIT_PARTIAL_FAILURE = 1
EXIT_TOTAL_FAILURE = 2
EXIT_CONFIG_ERROR = 3

REPORT_COLUMNS = [
    "VMName", "SubscriptionName", "SubscriptionId", "ResourceGroup",
    "OSDisk", "OSDiskSKU", "SnapshotName", "SnapshotSKU",
    "SnapshotType", "Status", "Timestamp",
]

RETRYABLE_EXCEPTIONS = (HttpResponseError, ServiceRequestError, ResourceNotFoundError)

logger = logging.getLogger("snapshot_backup")


# --------------------------------------------------------------------------
# Data models
# --------------------------------------------------------------------------

@dataclass
class VMTask:
    vm_name: str
    subscription_name: str
    resource_group: str

    @property
    def key(self) -> str:
        """Unique key used for checkpoint tracking."""
        return f"{self.subscription_name}|{self.resource_group}|{self.vm_name}".lower()


@dataclass
class SnapshotResult:
    vm_name: str
    subscription_name: str
    subscription_id: str
    resource_group: str
    os_disk: str
    os_disk_sku: str
    snapshot_name: str
    snapshot_sku: str
    snapshot_type: str
    status: str
    timestamp: str

    def to_row(self) -> Dict[str, str]:
        return {
            "VMName": self.vm_name,
            "SubscriptionName": self.subscription_name,
            "SubscriptionId": self.subscription_id,
            "ResourceGroup": self.resource_group,
            "OSDisk": self.os_disk,
            "OSDiskSKU": self.os_disk_sku,
            "SnapshotName": self.snapshot_name,
            "SnapshotSKU": self.snapshot_sku,
            "SnapshotType": self.snapshot_type,
            "Status": self.status,
            "Timestamp": self.timestamp,
        }

    @property
    def failed(self) -> bool:
        return self.status.startswith("Failed")


def _failed_result(task: VMTask, message: str, sub_id: str = "N/A") -> SnapshotResult:
    return SnapshotResult(
        vm_name=task.vm_name,
        subscription_name=task.subscription_name,
        subscription_id=sub_id,
        resource_group=task.resource_group,
        os_disk="N/A",
        os_disk_sku="N/A",
        snapshot_name="N/A",
        snapshot_sku="N/A",
        snapshot_type="Full",
        status=f"Failed: {message}",
        timestamp=datetime.now().isoformat(timespec="seconds"),
    )


# --------------------------------------------------------------------------
# Logging
# --------------------------------------------------------------------------

def setup_logging(log_level: str, log_file: Optional[str]) -> None:
    logger.setLevel(log_level.upper())
    fmt = logging.Formatter("%(asctime)s [%(levelname)-8s] %(threadName)s %(message)s")

    console = logging.StreamHandler(sys.stdout)
    console.setFormatter(fmt)
    logger.addHandler(console)

    if log_file:
        file_handler = RotatingFileHandler(log_file, maxBytes=5 * 1024 * 1024, backupCount=5)
        file_handler.setFormatter(fmt)
        logger.addHandler(file_handler)


# --------------------------------------------------------------------------
# Input handling
# --------------------------------------------------------------------------

def read_vm_list(path: str) -> List[VMTask]:
    """Read VM inventory from .xlsx or .csv. Expected columns (case-insensitive):
    VMName, SubscriptionId (subscription NAME, not GUID), ResourceGroup."""
    p = Path(path)
    if not p.exists():
        raise FileNotFoundError(f"Input file not found: {path}")

    rows: List[Dict[str, str]] = []

    if p.suffix.lower() in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(p, data_only=True, read_only=True)
        ws = wb.worksheets[0]
        header_row = next(ws.iter_rows(min_row=1, max_row=1, values_only=True))
        headers = [str(h).strip().lower() if h else "" for h in header_row]
        for raw_row in ws.iter_rows(min_row=2, values_only=True):
            if all(v is None for v in raw_row):
                continue
            rows.append(dict(zip(headers, raw_row)))
    elif p.suffix.lower() == ".csv":
        with p.open(newline="", encoding="utf-8-sig") as f:
            reader = csv.DictReader(f)
            for raw_row in reader:
                rows.append({k.strip().lower(): v for k, v in raw_row.items()})
    else:
        raise ValueError(f"Unsupported input format: {p.suffix} (use .xlsx or .csv)")

    tasks: List[VMTask] = []
    for i, row in enumerate(rows, start=2):
        vm_name = str(row.get("vmname") or "").strip()
        sub_name = str(row.get("subscriptionid") or row.get("subscription") or "").strip()
        rg = str(row.get("resourcegroup") or "").strip()
        if not (vm_name and sub_name and rg):
            logger.warning(f"Row {i}: skipping incomplete entry (vm_name/subscription/rg missing)")
            continue
        tasks.append(VMTask(vm_name=vm_name, subscription_name=sub_name, resource_group=rg))

    return tasks


# --------------------------------------------------------------------------
# Checkpoint / resume
# --------------------------------------------------------------------------

class Checkpoint:
    """Tracks successfully processed VMs across runs so --resume can skip them."""

    def __init__(self, path: str):
        self.path = Path(path)
        self._lock = Lock()
        self._completed: set = set()
        self._load()

    def _load(self) -> None:
        if self.path.exists():
            try:
                data = json.loads(self.path.read_text())
                self._completed = set(data.get("completed", []))
                logger.info(f"Checkpoint loaded: {len(self._completed)} previously completed VM(s)")
            except (json.JSONDecodeError, OSError) as e:
                logger.warning(f"Could not read checkpoint file ({e}); starting fresh")

    def is_done(self, key: str) -> bool:
        with self._lock:
            return key in self._completed

    def mark_done(self, key: str) -> None:
        with self._lock:
            self._completed.add(key)
            try:
                self.path.write_text(json.dumps({"completed": sorted(self._completed)}, indent=2))
            except OSError as e:
                logger.warning(f"Could not persist checkpoint: {e}")


# --------------------------------------------------------------------------
# Subscription resolution
# --------------------------------------------------------------------------

def build_subscription_map(credential) -> Dict[str, str]:
    """Builds {subscription display name (lowercased) -> subscription id}."""
    client = SubscriptionClient(credential)
    mapping: Dict[str, str] = {}
    for sub in client.subscriptions.list():
        if sub.display_name and sub.subscription_id:
            mapping[sub.display_name.strip().lower()] = sub.subscription_id
    return mapping


# --------------------------------------------------------------------------
# Retry helper
# --------------------------------------------------------------------------

def retry_with_backoff(fn, retries: int, base_delay: float, label: str):
    """Calls fn() with exponential backoff retry on transient Azure errors."""
    attempt = 1
    while True:
        try:
            return fn()
        except RETRYABLE_EXCEPTIONS as e:
            if attempt >= retries:
                raise
            delay = base_delay * (2 ** (attempt - 1))
            logger.warning(f"[{label}] attempt {attempt}/{retries} failed ({e}); retrying in {delay:.0f}s")
            time.sleep(delay)
            attempt += 1


# --------------------------------------------------------------------------
# Core per-VM snapshot logic
# --------------------------------------------------------------------------

def process_vm(
    task: VMTask,
    credential,
    sub_map: Dict[str, str],
    dry_run: bool,
    retries: int,
    base_delay: float,
    checkpoint: Optional[Checkpoint],
    date_suffix: str,
) -> SnapshotResult:

    if checkpoint and checkpoint.is_done(task.key):
        logger.info(f"[{task.vm_name}] SKIP — already completed in a previous run (checkpoint)")
        return SnapshotResult(
            vm_name=task.vm_name, subscription_name=task.subscription_name, subscription_id="N/A",
            resource_group=task.resource_group, os_disk="N/A", os_disk_sku="N/A",
            snapshot_name="N/A", snapshot_sku="N/A", snapshot_type="Full",
            status="Skipped (checkpoint)", timestamp=datetime.now().isoformat(timespec="seconds"),
        )

    sub_id = sub_map.get(task.subscription_name.strip().lower())
    if not sub_id:
        msg = f"Subscription '{task.subscription_name}' not found/accessible for current identity"
        logger.error(f"[{task.vm_name}] {msg}")
        return _failed_result(task, msg)

    logger.info(f"Processing VM: {task.vm_name} (sub='{task.subscription_name}', rg='{task.resource_group}')")

    try:
        compute_client = ComputeManagementClient(credential, sub_id)

        vm = retry_with_backoff(
            lambda: compute_client.virtual_machines.get(task.resource_group, task.vm_name),
            retries, base_delay, task.vm_name,
        )

        os_disk_name = vm.storage_profile.os_disk.name if vm.storage_profile and vm.storage_profile.os_disk else None
        if not os_disk_name:
            raise ValueError("OS Disk not found on VM")

        disk = retry_with_backoff(
            lambda: compute_client.disks.get(task.resource_group, os_disk_name),
            retries, base_delay, task.vm_name,
        )

        os_disk_sku = disk.sku.name if disk.sku and disk.sku.name else "Unknown"
        snapshot_sku = SNAPSHOT_SKU_MAP.get(os_disk_sku, DEFAULT_SNAPSHOT_SKU)
        snapshot_name = f"{task.vm_name}_OSDisk_Snapshot_{date_suffix}"

        logger.info(f"[{task.vm_name}] OS Disk: {os_disk_name} (SKU: {os_disk_sku}) -> Snapshot SKU: {snapshot_sku}")

        if dry_run:
            logger.info(f"[DRY-RUN] [{task.vm_name}] Would create snapshot '{snapshot_name}'")
            status = "Success (dry-run)"
        else:
            snapshot_params = {
                "location": disk.location,
                "incremental": False,
                "sku": {"name": snapshot_sku},
                "creation_data": {
                    "create_option": "Copy",
                    "source_resource_id": disk.id,
                },
            }

            def _create():
                poller = compute_client.snapshots.begin_create_or_update(
                    task.resource_group, snapshot_name, snapshot_params
                )
                return poller.result()

            retry_with_backoff(_create, retries, base_delay, task.vm_name)
            status = "Success"
            logger.info(f"[{task.vm_name}] FULL snapshot created: {snapshot_name} (SKU: {snapshot_sku})")
            if checkpoint:
                checkpoint.mark_done(task.key)

        return SnapshotResult(
            vm_name=task.vm_name, subscription_name=task.subscription_name, subscription_id=sub_id,
            resource_group=task.resource_group, os_disk=os_disk_name, os_disk_sku=os_disk_sku,
            snapshot_name=snapshot_name, snapshot_sku=snapshot_sku, snapshot_type="Full",
            status=status, timestamp=datetime.now().isoformat(timespec="seconds"),
        )

    except Exception as e:  # noqa: BLE001 - top-level safety net per VM
        logger.error(f"[{task.vm_name}] FAILED — {e}")
        return _failed_result(task, str(e), sub_id=sub_id)


# --------------------------------------------------------------------------
# Reporting
# --------------------------------------------------------------------------

def write_report(results: List[SnapshotResult], output_path: str) -> None:
    with open(output_path, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=REPORT_COLUMNS)
        writer.writeheader()
        for r in results:
            writer.writerow(r.to_row())
    logger.info(f"Report saved: {output_path}")


# --------------------------------------------------------------------------
# CLI / main
# --------------------------------------------------------------------------

def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Create FULL OS-disk snapshots for VMs listed in an input file."
    )
    parser.add_argument("--input", required=True, help="Path to vm_list.xlsx or .csv")
    parser.add_argument("--output", default=None,
                         help="Path for CSV report (default: Snapshot_Report_<timestamp>.csv)")
    parser.add_argument("--workers", type=int, default=5, help="Parallel worker threads (default: 5)")
    parser.add_argument("--retries", type=int, default=3, help="Retry attempts per Azure call (default: 3)")
    parser.add_argument("--retry-delay", type=float, default=5.0,
                         help="Base retry delay in seconds, doubles each attempt (default: 5)")
    parser.add_argument("--dry-run", action="store_true", help="Simulate without creating snapshots")
    parser.add_argument("--resume", action="store_true", help="Skip VMs already completed (uses checkpoint file)")
    parser.add_argument("--checkpoint-file", default="snapshot_checkpoint.json",
                         help="Checkpoint file path (default: snapshot_checkpoint.json)")
    parser.add_argument("--log-file", default=None, help="Optional log file path (rotating, 5MB x5)")
    parser.add_argument("--log-level", default="INFO",
                         choices=["DEBUG", "INFO", "WARNING", "ERROR"], help="Logging verbosity")
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    setup_logging(args.log_level, args.log_file)

    if args.dry_run:
        logger.info("=== DRY-RUN MODE — no snapshots will be created ===")

    try:
        vm_tasks = read_vm_list(args.input)
    except Exception as e:
        logger.critical(f"Failed to read input file '{args.input}': {e}")
        sys.exit(EXIT_CONFIG_ERROR)

    if not vm_tasks:
        logger.critical("No valid VM entries found in input file.")
        sys.exit(EXIT_CONFIG_ERROR)

    logger.info(f"Loaded {len(vm_tasks)} VM(s) from {args.input}")

    try:
        credential = DefaultAzureCredential()
        sub_map = build_subscription_map(credential)
        logger.info(f"Resolved {len(sub_map)} subscription(s) visible to current identity")
    except Exception as e:
        logger.critical(f"Authentication / subscription lookup failed: {e}")
        sys.exit(EXIT_CONFIG_ERROR)

    checkpoint = Checkpoint(args.checkpoint_file) if args.resume else None
    date_suffix = datetime.now().strftime("%d_%m_%Y_%H_%M")

    results: List[SnapshotResult] = []
    results_lock = Lock()

    with ThreadPoolExecutor(max_workers=args.workers, thread_name_prefix="snap") as executor:
        future_to_task = {
            executor.submit(
                process_vm, task, credential, sub_map, args.dry_run,
                args.retries, args.retry_delay, checkpoint, date_suffix,
            ): task
            for task in vm_tasks
        }
        for future in as_completed(future_to_task):
            task = future_to_task[future]
            try:
                result = future.result()
            except Exception as e:  # noqa: BLE001 - defensive: thread itself crashed
                logger.error(f"[{task.vm_name}] Unhandled exception in worker: {e}")
                result = _failed_result(task, f"Unhandled exception: {e}")
            with results_lock:
                results.append(result)

    output_path = args.output or f"Snapshot_Report_{date_suffix}.csv"
    write_report(results, output_path)

    failed = sum(1 for r in results if r.failed)
    skipped = sum(1 for r in results if r.status.startswith("Skipped"))
    succeeded = len(results) - failed - skipped

    logger.info(
        f"Run complete: {succeeded} succeeded, {failed} failed, {skipped} skipped "
        f"(total {len(results)})"
    )

    if failed == 0:
        sys.exit(EXIT_SUCCESS)
    elif succeeded > 0:
        sys.exit(EXIT_PARTIAL_FAILURE)
    else:
        sys.exit(EXIT_TOTAL_FAILURE)


if __name__ == "__main__":
    main()
