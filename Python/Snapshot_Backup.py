"""
Snapshot_Backup.py
==================
Production-equivalent of Snapshot_Backup.ps1

Creates FULL OS-Disk snapshots for every VM listed in vm_list.xlsx.
Snapshot SKU is auto-mapped from the OS disk SKU (same logic as the
PowerShell original).  Results are written to Snapshot_Report.csv and
also to Snapshot_Report.xlsx for easy review.

vm_list.xlsx uses SubscriptionName (human-readable) instead of
SubscriptionId.  The script resolves names to IDs automatically at
startup using the Azure Subscription API and caches the mapping for
the entire run.

FEATURES OVER THE POWERSHELL ORIGINAL
--------------------------------------
  • Dry-run mode              (--dry-run)  — validates everything, skips create
  • Parallel execution         (--workers N) — process multiple VMs concurrently
  • Checkpoint / resume        (--checkpoint) — skip VMs already done on a re-run
  • Structured logging to file + console with timestamps and log levels
  • Per-VM retry with back-off on transient Azure API failures
  • Rich Excel report with colour-coded status column
  • Input validation           — catches bad rows before touching Azure
  • Graceful Ctrl-C            — saves partial results before exiting

INSTALL
-------
    pip install azure-identity azure-mgmt-compute azure-mgmt-resource \
                azure-mgmt-subscription openpyxl pandas

AUTHENTICATION  (DefaultAzureCredential, tried in order)
---------------
    1. AZURE_CLIENT_ID / AZURE_TENANT_ID / AZURE_CLIENT_SECRET
    2. Managed Identity
    3. Azure CLI  (az login)
    4. Interactive browser login

USAGE
-----
    # Normal run — reads vm_list.xlsx, writes Snapshot_Report.csv / .xlsx
    python Snapshot_Backup.py

    # Custom paths
    python Snapshot_Backup.py --input  vm_list.xlsx --report Snapshot_Report.csv

    # Dry-run (no snapshots created)
    python Snapshot_Backup.py --dry-run

    # 4 VMs in parallel, retry up to 5 times per VM
    python Snapshot_Backup.py --workers 4 --retries 5

    # Resume an interrupted run (skips already-successful VMs)
    python Snapshot_Backup.py --checkpoint

REQUIRED PERMISSIONS
--------------------
    Microsoft.Compute/disks/read
    Microsoft.Compute/virtualMachines/read
    Microsoft.Compute/snapshots/write
"""

import argparse
import csv
import json
import logging
import signal
import sys
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timezone
from pathlib import Path
from threading import Lock

# ── dependency check ──────────────────────────────────────────────────────────
MISSING = []
try:
    from azure.identity import DefaultAzureCredential
except ImportError:
    MISSING.append("azure-identity")
try:
    from azure.mgmt.compute import ComputeManagementClient
    from azure.mgmt.compute.models import (
        SnapshotUpdate,
        CreationData,
        Snapshot,
        SnapshotSku,
        SnapshotStorageAccountTypes,
    )
    from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
except ImportError:
    MISSING.append("azure-mgmt-compute")
try:
    from azure.mgmt.resource.subscriptions import SubscriptionClient
except ImportError:
    MISSING.append("azure-mgmt-resource")
try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    MISSING.append("openpyxl")
try:
    import pandas as pd
except ImportError:
    MISSING.append("pandas")

if MISSING:
    print(f"\n[ERROR] Missing packages: {', '.join(MISSING)}")
    print(f"  pip install {' '.join(MISSING)}")
    sys.exit(1)


# ══════════════════════════════════════════════════════════════════════════════
#  CONSTANTS
# ══════════════════════════════════════════════════════════════════════════════

DEFAULT_INPUT      = "vm_list.xlsx"
DEFAULT_REPORT_CSV = "Snapshot_Report.csv"
DEFAULT_REPORT_XLS = "Snapshot_Report.xlsx"
DEFAULT_LOG        = "Snapshot_Backup.log"
DEFAULT_CHECKPOINT = "snapshot_checkpoint.json"
DEFAULT_WORKERS    = 1
DEFAULT_RETRIES    = 3
DEFAULT_RETRY_WAIT = 10   # seconds between retries

# OS Disk SKU  →  Snapshot SKU  (mirrors PowerShell switch block exactly)
SKU_MAP: dict[str, str] = {
    "Premium_ZRS":     "Premium_LRS",
    "StandardSSD_ZRS": "Standard_ZRS",
    "StandardSSD_LRS": "Standard_LRS",
    "Premium_LRS":     "Premium_LRS",
    "Standard_LRS":    "Standard_LRS",
}
DEFAULT_SNAPSHOT_SKU = "Standard_LRS"

# Date suffix format matching the PowerShell: dd_MM_yyyy_HH_mm
DATE_SUFFIX = datetime.now().strftime("%d_%m_%Y_%H_%M")


# ══════════════════════════════════════════════════════════════════════════════
#  LOGGING
# ══════════════════════════════════════════════════════════════════════════════

def setup_logging(log_path: str) -> logging.Logger:
    logger = logging.getLogger("SnapshotBackup")
    logger.setLevel(logging.DEBUG)

    fmt = logging.Formatter(
        "%(asctime)s  %(levelname)-8s  %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )

    # File handler — DEBUG and above
    fh = logging.FileHandler(log_path, encoding="utf-8")
    fh.setLevel(logging.DEBUG)
    fh.setFormatter(fmt)

    # Console handler — INFO and above
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)
    ch.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(ch)
    return logger


# ══════════════════════════════════════════════════════════════════════════════
#  CHECKPOINT
# ══════════════════════════════════════════════════════════════════════════════

class Checkpoint:
    """Track which VMs completed successfully so interrupted runs can resume."""

    def __init__(self, path: str):
        self._path = Path(path)
        self._done: set[str] = set()
        self._lock = Lock()
        self._load()

    def _key(self, vm_name: str, sub_name: str, rg: str) -> str:
        return f"{sub_name}/{rg}/{vm_name}".lower()

    def _load(self):
        if self._path.exists():
            try:
                with open(self._path, encoding="utf-8") as f:
                    self._done = set(json.load(f).get("completed", []))
            except Exception:
                self._done = set()

    def _save(self):
        with open(self._path, "w", encoding="utf-8") as f:
            json.dump({"completed": list(self._done)}, f, indent=2)

    def is_done(self, vm_name: str, sub_name: str, rg: str) -> bool:
        return self._key(vm_name, sub_name, rg) in self._done

    def mark_done(self, vm_name: str, sub_name: str, rg: str):
        with self._lock:
            self._done.add(self._key(vm_name, sub_name, rg))
            self._save()

    def reset(self):
        with self._lock:
            self._done = set()
            if self._path.exists():
                self._path.unlink()


# ══════════════════════════════════════════════════════════════════════════════
#  INPUT VALIDATION
# ══════════════════════════════════════════════════════════════════════════════

REQUIRED_COLUMNS = {"VMName", "SubscriptionName", "ResourceGroup"}


# ══════════════════════════════════════════════════════════════════════════════
#  SUBSCRIPTION NAME → ID RESOLUTION
# ══════════════════════════════════════════════════════════════════════════════

def build_subscription_map(credential, logger: logging.Logger) -> dict[str, str]:
    """
    Return a dict of {subscription_name_lower: subscription_id} for every
    enabled subscription visible to the credential.
    Called once at startup; result cached for the whole run.
    """
    logger.info("🔎 Fetching subscription list from Azure ...")
    try:
        client = SubscriptionClient(credential)
        mapping: dict[str, str] = {}
        for sub in client.subscriptions.list():
            if sub.state and sub.state.lower() == "enabled":
                mapping[sub.display_name.strip().lower()] = sub.subscription_id
        logger.info("✔  %d enabled subscription(s) found", len(mapping))
        return mapping
    except Exception as exc:
        logger.error("❌ Could not list subscriptions: %s", exc)
        logger.error(
            "   Ensure the credential has 'Reader' access at the tenant/management-group level."
        )
        sys.exit(1)


def resolve_subscription_id(
    sub_name: str,
    sub_map: dict[str, str],
    logger: logging.Logger,
    vm_name: str = "",
) -> str | None:
    """
    Look up a subscription ID by its display name (case-insensitive).
    Returns None and logs an error if not found.
    """
    sub_id = sub_map.get(sub_name.strip().lower())
    if sub_id is None:
        logger.error(
            "❌ Subscription name '%s' not found (VM: %s). "
            "Available names: %s",
            sub_name,
            vm_name,
            sorted(sub_map.keys()),
        )
    return sub_id


def load_vm_list(path: str, logger: logging.Logger) -> list[dict]:
    """Read vm_list.xlsx, validate required columns, return list of VM dicts."""
    try:
        df = pd.read_excel(path, dtype=str)
    except FileNotFoundError:
        logger.error("❌ Input file not found: %s", path)
        sys.exit(1)
    except Exception as exc:
        logger.error("❌ Unable to read Excel file: %s", exc)
        sys.exit(1)

    # Normalise column names (strip whitespace)
    df.columns = [c.strip() for c in df.columns]

    missing_cols = REQUIRED_COLUMNS - set(df.columns)
    if missing_cols:
        logger.error(
            "❌ Excel is missing required columns: %s  "
            "(found: %s)",
            missing_cols,
            list(df.columns),
        )
        sys.exit(1)

    # Drop completely blank rows
    df = df.dropna(subset=["VMName", "SubscriptionName", "ResourceGroup"])

    # Strip whitespace from all string values
    for col in df.columns:
        df[col] = df[col].astype(str).str.strip()

    vms = df[["VMName", "SubscriptionName", "ResourceGroup"]].to_dict("records")

    # Per-row validation
    valid = []
    for i, row in enumerate(vms, start=2):   # row 2 = first data row in Excel
        if not row["VMName"] or row["VMName"].lower() == "nan":
            logger.warning("Row %d: Blank VMName — skipping", i)
            continue
        if not row["SubscriptionName"] or row["SubscriptionName"].lower() == "nan":
            logger.warning("Row %d: Blank SubscriptionName for VM '%s' — skipping",
                           i, row["VMName"])
            continue
        if not row["ResourceGroup"] or row["ResourceGroup"].lower() == "nan":
            logger.warning("Row %d: Blank ResourceGroup for VM '%s' — skipping",
                           i, row["VMName"])
            continue
        valid.append(row)

    logger.info("📋 VM list loaded: %d valid entries from %s", len(valid), path)
    return valid


# ══════════════════════════════════════════════════════════════════════════════
#  SKU MAPPING
# ══════════════════════════════════════════════════════════════════════════════

def map_snapshot_sku(os_disk_sku: str, logger: logging.Logger) -> str:
    """
    Map OS disk SKU to a valid snapshot SKU.
    Mirrors the PowerShell switch block exactly.
    Logs a warning if the source SKU is unrecognised.
    """
    snap_sku = SKU_MAP.get(os_disk_sku)
    if snap_sku is None:
        logger.warning(
            "⚠  Unrecognised OS disk SKU '%s' — defaulting to '%s'",
            os_disk_sku,
            DEFAULT_SNAPSHOT_SKU,
        )
        snap_sku = DEFAULT_SNAPSHOT_SKU
    return snap_sku


# ══════════════════════════════════════════════════════════════════════════════
#  SNAPSHOT CREATION (single VM)
# ══════════════════════════════════════════════════════════════════════════════

def process_vm(
    vm: dict,
    credential,
    sub_map: dict[str, str],
    date_suffix: str,
    dry_run: bool,
    max_retries: int,
    retry_wait: int,
    logger: logging.Logger,
) -> dict:
    """
    Process one VM: resolve subscription name → ID, fetch OS disk,
    map SKU, create FULL snapshot.
    Returns a result record dict.

    Retries up to max_retries times on transient Azure API failures.
    """
    vm_name  = vm["VMName"]
    sub_name = vm["SubscriptionName"]
    rg       = vm["ResourceGroup"]
    ts       = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S UTC")

    def _fail(msg: str) -> dict:
        logger.error("❌  [%s] %s", vm_name, msg)
        return {
            "VMName":           vm_name,
            "SubscriptionName": sub_name,
            "SubscriptionId":   "N/A",
            "ResourceGroup":    rg,
            "OSDisk":           "N/A",
            "OSDiskSKU":        "N/A",
            "SnapshotName":     "N/A",
            "SnapshotSKU":      "N/A",
            "SnapshotType":     "Full",
            "Status":           f"Failed: {msg}",
            "Timestamp":        ts,
        }

    # ── Resolve subscription name → ID ────────────────────────────────────────
    sub_id = resolve_subscription_id(sub_name, sub_map, logger, vm_name)
    if sub_id is None:
        return _fail(f"Subscription name '{sub_name}' could not be resolved to an ID")

    logger.info("➡  Processing VM: %s  (Sub: %s [%s]  RG: %s)",
                vm_name, sub_name, sub_id, rg)

    # One ComputeManagementClient per subscription (thread-safe to construct)
    try:
        compute = ComputeManagementClient(credential, sub_id)
    except Exception as exc:
        return _fail(f"Could not create compute client: {exc}")

    # ── Fetch VM ──────────────────────────────────────────────────────────────
    for attempt in range(1, max_retries + 1):
        try:
            vm_obj = compute.virtual_machines.get(rg, vm_name)
            break
        except ResourceNotFoundError:
            return _fail(f"VM '{vm_name}' not found in RG '{rg}'")
        except HttpResponseError as exc:
            if attempt < max_retries:
                logger.warning(
                    "⚡  [%s] VM fetch attempt %d/%d failed (%s) — retrying in %ds",
                    vm_name, attempt, max_retries, exc.error.code if exc.error else str(exc)[:60],
                    retry_wait,
                )
                time.sleep(retry_wait)
            else:
                return _fail(f"VM fetch failed after {max_retries} attempts: {exc}")
        except Exception as exc:
            return _fail(f"Unexpected error fetching VM: {exc}")

    # ── OS Disk ───────────────────────────────────────────────────────────────
    try:
        os_disk_name = vm_obj.storage_profile.os_disk.name
        if not os_disk_name:
            return _fail("OS disk name is empty")
    except AttributeError:
        return _fail("StorageProfile / OsDisk not present on VM object")

    for attempt in range(1, max_retries + 1):
        try:
            os_disk = compute.disks.get(rg, os_disk_name)
            break
        except ResourceNotFoundError:
            return _fail(f"OS disk '{os_disk_name}' not found in RG '{rg}'")
        except HttpResponseError as exc:
            if attempt < max_retries:
                logger.warning(
                    "⚡  [%s] Disk fetch attempt %d/%d failed — retrying in %ds",
                    vm_name, attempt, max_retries, retry_wait,
                )
                time.sleep(retry_wait)
            else:
                return _fail(f"Disk fetch failed after {max_retries} attempts: {exc}")
        except Exception as exc:
            return _fail(f"Unexpected error fetching disk: {exc}")

    os_disk_sku = os_disk.sku.name if os_disk.sku else "Standard_LRS"
    logger.info("✔  [%s] OS Disk: %s  (SKU: %s)", vm_name, os_disk_name, os_disk_sku)

    # ── SKU mapping ───────────────────────────────────────────────────────────
    snapshot_sku = map_snapshot_sku(os_disk_sku, logger)
    logger.info("📌 [%s] Snapshot SKU selected: %s", vm_name, snapshot_sku)

    # ── Snapshot name ─────────────────────────────────────────────────────────
    snapshot_name = f"{vm_name}_OSDisk_Snapshot_{date_suffix}"

    # ── Dry-run bypass ────────────────────────────────────────────────────────
    if dry_run:
        logger.info(
            "🔍 [DRY-RUN] Would create FULL snapshot: %s  SKU: %s  Location: %s",
            snapshot_name, snapshot_sku, os_disk.location,
        )
        return {
            "VMName":           vm_name,
            "SubscriptionName": sub_name,
            "SubscriptionId":   sub_id,
            "ResourceGroup":    rg,
            "OSDisk":           os_disk_name,
            "OSDiskSKU":        os_disk_sku,
            "SnapshotName":     snapshot_name,
            "SnapshotSKU":      snapshot_sku,
            "SnapshotType":     "Full",
            "Status":           "DryRun — not created",
            "Timestamp":        ts,
        }

    # ── Create FULL snapshot (Incremental = False) ────────────────────────────
    snapshot_params = Snapshot(
        location=os_disk.location,
        creation_data=CreationData(
            create_option="Copy",
            source_uri=os_disk.id,
        ),
        sku=SnapshotSku(name=snapshot_sku),
        incremental=False,          # FULL snapshot — mirrors PowerShell exactly
    )

    for attempt in range(1, max_retries + 1):
        try:
            poller = compute.snapshots.begin_create_or_update(
                rg, snapshot_name, snapshot_params
            )
            poller.result()   # wait for long-running operation to complete
            logger.info(
                "✅ [%s] FULL Snapshot created: %s  (SKU: %s)",
                vm_name, snapshot_name, snapshot_sku,
            )
            break
        except HttpResponseError as exc:
            code = exc.error.code if exc.error else "Unknown"
            if attempt < max_retries and code not in (
                "Conflict", "InvalidParameter", "AuthorizationFailed"
            ):
                logger.warning(
                    "⚡  [%s] Snapshot create attempt %d/%d failed (%s) — "
                    "retrying in %ds",
                    vm_name, attempt, max_retries, code, retry_wait,
                )
                time.sleep(retry_wait)
            else:
                return _fail(
                    f"Snapshot creation failed after {attempt} attempt(s): {exc}"
                )
        except Exception as exc:
            return _fail(f"Unexpected error during snapshot creation: {exc}")

    return {
        "VMName":           vm_name,
        "SubscriptionName": sub_name,
        "SubscriptionId":   sub_id,
        "ResourceGroup":    rg,
        "OSDisk":           os_disk_name,
        "OSDiskSKU":        os_disk_sku,
        "SnapshotName":     snapshot_name,
        "SnapshotSKU":      snapshot_sku,
        "SnapshotType":     "Full",
        "Status":           "Success",
        "Timestamp":        ts,
    }


# ══════════════════════════════════════════════════════════════════════════════
#  CSV REPORT
# ══════════════════════════════════════════════════════════════════════════════

REPORT_COLUMNS = [
    "VMName", "SubscriptionName", "SubscriptionId", "ResourceGroup",
    "OSDisk", "OSDiskSKU",
    "SnapshotName", "SnapshotSKU", "SnapshotType",
    "Status", "Timestamp",
]


def write_csv(results: list[dict], path: str, logger: logging.Logger):
    try:
        with open(path, "w", newline="", encoding="utf-8-sig") as f:   # utf-8-sig for Excel
            writer = csv.DictWriter(f, fieldnames=REPORT_COLUMNS, extrasaction="ignore")
            writer.writeheader()
            writer.writerows(results)
        logger.info("📁 CSV report saved: %s", path)
    except Exception as exc:
        logger.error("❌ Could not write CSV report: %s", exc)


# ══════════════════════════════════════════════════════════════════════════════
#  EXCEL REPORT
# ══════════════════════════════════════════════════════════════════════════════

_CLR = {
    "header":   "1F3864",
    "success":  "E2EFDA",
    "failed":   "FCE4D6",
    "dryrun":   "FFF2CC",
    "skipped":  "EDEDED",
    "alt_row":  "EBF3FB",
    "white":    "FFFFFF",
}

def _thin():
    s = Side(style="thin", color="BFBFBF")
    return Border(left=s, right=s, top=s, bottom=s)


def write_xlsx(results: list[dict], path: str, logger: logging.Logger):
    try:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Snapshot Report"

        # ── Header row ────────────────────────────────────────────────────────
        for ci, col in enumerate(REPORT_COLUMNS, start=1):
            cell = ws.cell(row=1, column=ci, value=col)
            cell.font      = Font(bold=True, color="FFFFFF", name="Arial", size=10)
            cell.fill      = PatternFill("solid", start_color=_CLR["header"])
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border    = _thin()
        ws.row_dimensions[1].height = 22

        # ── Data rows ─────────────────────────────────────────────────────────
        for ri, row in enumerate(results, start=2):
            status = str(row.get("Status", ""))

            if status == "Success":
                row_bg = _CLR["success"]
            elif status.startswith("DryRun"):
                row_bg = _CLR["dryrun"]
            elif status == "Skipped":
                row_bg = _CLR["skipped"]
            else:
                row_bg = _CLR["failed"]

            for ci, col in enumerate(REPORT_COLUMNS, start=1):
                val  = row.get(col, "")
                cell = ws.cell(row=ri, column=ci, value=val)
                cell.fill      = PatternFill("solid", start_color=row_bg)
                cell.font      = Font(name="Arial", size=9)
                cell.alignment = Alignment(vertical="center")
                cell.border    = _thin()

        # ── Summary panel (below data) ────────────────────────────────────────
        blank_row = len(results) + 3
        total     = len(results)
        succeeded = sum(1 for r in results if r.get("Status") == "Success")
        failed    = sum(1 for r in results if str(r.get("Status","")).startswith("Failed"))
        skipped   = sum(1 for r in results if r.get("Status") == "Skipped")
        dry       = sum(1 for r in results if str(r.get("Status","")).startswith("DryRun"))

        summary = [
            ("Total VMs",     total),
            ("Succeeded",     succeeded),
            ("Failed",        failed),
            ("Skipped",       skipped),
            ("Dry-run",       dry),
        ]
        ws.cell(blank_row, 1, "SUMMARY").font = Font(bold=True, name="Arial", size=10)
        for i, (k, v) in enumerate(summary):
            ws.cell(blank_row + 1 + i, 1, k).font  = Font(name="Arial", size=9, bold=True)
            ws.cell(blank_row + 1 + i, 2, v).font  = Font(name="Arial", size=9)

        # ── Column widths ─────────────────────────────────────────────────────
        for col in ws.columns:
            max_len = max(
                (len(str(c.value)) for c in col if c.value is not None),
                default=8,
            )
            ws.column_dimensions[
                get_column_letter(col[0].column)
            ].width = min(max_len + 3, 60)

        ws.freeze_panes = "A2"

        wb.save(path)
        logger.info("📊 Excel report saved: %s", path)

    except Exception as exc:
        logger.error("❌ Could not write Excel report: %s", exc)


# ══════════════════════════════════════════════════════════════════════════════
#  PRINT FINAL SUMMARY TO CONSOLE
# ══════════════════════════════════════════════════════════════════════════════

def print_summary(results: list[dict], logger: logging.Logger):
    total     = len(results)
    succeeded = sum(1 for r in results if r.get("Status") == "Success")
    failed    = [r for r in results if str(r.get("Status", "")).startswith("Failed")]
    skipped   = sum(1 for r in results if r.get("Status") == "Skipped")
    dry       = sum(1 for r in results if str(r.get("Status", "")).startswith("DryRun"))

    logger.info("=" * 64)
    logger.info("  SNAPSHOT BACKUP SUMMARY")
    logger.info("=" * 64)
    logger.info("  Total VMs processed : %d", total)
    logger.info("  ✅  Succeeded        : %d", succeeded)
    logger.info("  ❌  Failed           : %d", len(failed))
    logger.info("  ⏭   Skipped          : %d", skipped)
    logger.info("  🔍  Dry-run          : %d", dry)
    logger.info("=" * 64)

    if failed:
        logger.warning("Failed VMs:")
        for r in failed:
            logger.warning("  %-35s  %s", r["VMName"], r["Status"])


# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════

def main():
    # ── CLI ───────────────────────────────────────────────────────────────────
    parser = argparse.ArgumentParser(
        description="Create full OS-disk snapshots for VMs in vm_list.xlsx",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    parser.add_argument("--input",      "-i", default=DEFAULT_INPUT,
                        help=f"Input XLSX (default: {DEFAULT_INPUT})")
    parser.add_argument("--report",     "-r", default=DEFAULT_REPORT_CSV,
                        help=f"Output CSV (default: {DEFAULT_REPORT_CSV})")
    parser.add_argument("--log",              default=DEFAULT_LOG,
                        help=f"Log file (default: {DEFAULT_LOG})")
    parser.add_argument("--checkpoint", "-c", default=DEFAULT_CHECKPOINT,
                        help=f"Checkpoint JSON (default: {DEFAULT_CHECKPOINT})")
    parser.add_argument("--workers",    "-w", type=int, default=DEFAULT_WORKERS,
                        help=f"Parallel workers (default: {DEFAULT_WORKERS})")
    parser.add_argument("--retries",          type=int, default=DEFAULT_RETRIES,
                        help=f"Max retries per VM (default: {DEFAULT_RETRIES})")
    parser.add_argument("--retry-wait",       type=int, default=DEFAULT_RETRY_WAIT,
                        help=f"Seconds between retries (default: {DEFAULT_RETRY_WAIT})")
    parser.add_argument("--dry-run",    action="store_true",
                        help="Validate and plan only — do not create snapshots")
    parser.add_argument("--resume",     action="store_true",
                        help="Skip VMs already marked done in the checkpoint file")
    parser.add_argument("--reset",      action="store_true",
                        help="Delete checkpoint and start fresh")
    args = parser.parse_args()

    # ── Logging ───────────────────────────────────────────────────────────────
    logger = setup_logging(args.log)
    logger.info("=" * 64)
    logger.info("  Azure VM OS-Disk Snapshot Backup")
    logger.info("=" * 64)
    logger.info("  Input        : %s", args.input)
    logger.info("  Report CSV   : %s", args.report)
    logger.info("  Report XLSX  : %s", DEFAULT_REPORT_XLS)
    logger.info("  Log          : %s", args.log)
    logger.info("  Workers      : %d", args.workers)
    logger.info("  Retries      : %d", args.retries)
    logger.info("  Dry-run      : %s", args.dry_run)
    logger.info("  Resume       : %s", args.resume)
    logger.info("  Date suffix  : %s", DATE_SUFFIX)
    logger.info("=" * 64)

    # ── Checkpoint ────────────────────────────────────────────────────────────
    chk = Checkpoint(args.checkpoint)
    if args.reset:
        chk.reset()
        logger.info("🗑  Checkpoint reset")

    # ── Load VM list ──────────────────────────────────────────────────────────
    vm_list = load_vm_list(args.input, logger)
    if not vm_list:
        logger.error("❌ No valid VMs to process. Exiting.")
        sys.exit(1)

    # ── Azure auth ────────────────────────────────────────────────────────────
    logger.info("🔐 Authenticating with Azure (DefaultAzureCredential) ...")
    try:
        credential = DefaultAzureCredential()
        # Force a token fetch now to surface auth problems early
        credential.get_token("https://management.azure.com/.default")
        logger.info("✔  Authentication successful")
    except Exception as exc:
        logger.error("❌ Azure authentication failed: %s", exc)
        logger.error(
            "   Run 'az login' or set AZURE_CLIENT_ID / AZURE_TENANT_ID / "
            "AZURE_CLIENT_SECRET environment variables."
        )
        sys.exit(1)

    # ── Build subscription name → ID map ──────────────────────────────────────
    sub_map = build_subscription_map(credential, logger)

    # Validate that every subscription name in the VM list is resolvable
    # before doing any Azure work, so the user gets all errors upfront.
    unresolved = 0
    seen_names: set[str] = set()
    for vm in vm_list:
        name = vm["SubscriptionName"]
        if name in seen_names:
            continue
        seen_names.add(name)
        if resolve_subscription_id(name, sub_map, logger, vm["VMName"]) is None:
            unresolved += 1
    if unresolved:
        logger.error(
            "❌ %d subscription name(s) could not be resolved. "
            "Fix vm_list.xlsx and rerun.",
            unresolved,
        )
        sys.exit(1)
    logger.info("✔  All subscription names resolved successfully")

    # ── Graceful Ctrl-C ───────────────────────────────────────────────────────
    interrupted = [False]

    def _handle_interrupt(sig, frame):
        logger.warning("\n⚠  Interrupted — saving partial results …")
        interrupted[0] = True

    signal.signal(signal.SIGINT,  _handle_interrupt)
    signal.signal(signal.SIGTERM, _handle_interrupt)

    # ── Process VMs ───────────────────────────────────────────────────────────
    results:    list[dict] = []
    results_lock           = Lock()

    def _run_vm(vm: dict) -> dict:
        """Wrapper executed by each worker thread."""
        vm_name  = vm["VMName"]
        sub_name = vm["SubscriptionName"]
        rg       = vm["ResourceGroup"]

        # Resume: skip VMs already done
        if args.resume and chk.is_done(vm_name, sub_name, rg):
            logger.info("⏭  Skipping (already done): %s", vm_name)
            return {
                "VMName":           vm_name,
                "SubscriptionName": sub_name,
                "SubscriptionId":   "N/A",
                "ResourceGroup":    rg,
                "OSDisk":           "N/A",
                "OSDiskSKU":        "N/A",
                "SnapshotName":     "N/A",
                "SnapshotSKU":      "N/A",
                "SnapshotType":     "Full",
                "Status":           "Skipped",
                "Timestamp":        datetime.now(timezone.utc).strftime(
                                        "%Y-%m-%d %H:%M:%S UTC"),
            }

        result = process_vm(
            vm          = vm,
            credential  = credential,
            sub_map     = sub_map,
            date_suffix = DATE_SUFFIX,
            dry_run     = args.dry_run,
            max_retries = args.retries,
            retry_wait  = args.retry_wait,
            logger      = logger,
        )

        if result["Status"] == "Success":
            chk.mark_done(vm_name, sub_name, rg)

        return result

    if args.workers == 1:
        # Serial execution — simpler, easier to follow in logs
        for vm in vm_list:
            if interrupted[0]:
                break
            row = _run_vm(vm)
            results.append(row)
    else:
        # Parallel execution
        with ThreadPoolExecutor(max_workers=args.workers) as executor:
            futures = {executor.submit(_run_vm, vm): vm for vm in vm_list}
            for future in as_completed(futures):
                if interrupted[0]:
                    break
                try:
                    row = future.result()
                except Exception as exc:
                    vm  = futures[future]
                    row = {
                        "VMName":           vm["VMName"],
                        "SubscriptionName": vm["SubscriptionName"],
                        "SubscriptionId":   "N/A",
                        "ResourceGroup":    vm["ResourceGroup"],
                        "OSDisk":           "N/A",
                        "OSDiskSKU":        "N/A",
                        "SnapshotName":     "N/A",
                        "SnapshotSKU":      "N/A",
                        "SnapshotType":     "Full",
                        "Status":           f"Failed: Thread error — {exc}",
                        "Timestamp":        datetime.now(timezone.utc).strftime(
                                                "%Y-%m-%d %H:%M:%S UTC"),
                    }
                with results_lock:
                    results.append(row)

    # ── Write reports ─────────────────────────────────────────────────────────
    if results:
        write_csv(results,  args.report,      logger)
        write_xlsx(results, DEFAULT_REPORT_XLS, logger)

    print_summary(results, logger)

    if interrupted[0]:
        logger.warning(
            "⚠  Run was interrupted. Rerun with --resume to continue from "
            "where it left off."
        )

    # Exit with non-zero code if any VM failed (useful for CI/CD pipelines)
    any_failed = any(str(r.get("Status", "")).startswith("Failed") for r in results)
    sys.exit(1 if any_failed else 0)


if __name__ == "__main__":
    main()
