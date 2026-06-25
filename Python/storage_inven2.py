#!/usr/bin/env python3
# ============================================================
# azure_storage_report.py
# Azure Storage Performance & Metrics Report
# Features:
#   - Retry logic with exponential backoff
#   - Checkpoint/resume — restarts from last saved point
#   - Real-time CSV append — no data loss on abort
#   - All requested columns including security fields
# ============================================================

import os
import sys
import csv
import json
import time
import signal
import logging
import argparse
import datetime
import traceback
import importlib
import subprocess
import warnings
warnings.filterwarnings("ignore")

# ══════════════════════════════════════════════════════════════
# DEPENDENCY AUTO-INSTALL
# ══════════════════════════════════════════════════════════════
REQUIRED = {
    "azure.identity"         : "azure-identity",
    "azure.mgmt.storage"     : "azure-mgmt-storage",
    "azure.mgmt.monitor"     : "azure-mgmt-monitor",
    "azure.mgmt.resource"    : "azure-mgmt-resource",
    "azure.mgmt.subscription": "azure-mgmt-subscription",
    "pandas"                 : "pandas",
    "openpyxl"               : "openpyxl",
    "tabulate"               : "tabulate",
    "tenacity"               : "tenacity",
}

for module, package in REQUIRED.items():
    try:
        importlib.import_module(module)
    except ImportError:
        print(f"Installing {package}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package, "-q"])

# ── Imports ───────────────────────────────────────────────────
from azure.identity import DefaultAzureCredential, AzureCliCredential
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.subscription import SubscriptionClient
from azure.core.exceptions import HttpResponseError, ServiceRequestError
from tenacity import (
    retry, stop_after_attempt, wait_exponential,
    retry_if_exception_type, before_sleep_log
)
import pandas as pd
from tabulate import tabulate

# ══════════════════════════════════════════════════════════════
# LOGGING SETUP
# ══════════════════════════════════════════════════════════════
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    handlers=[
        logging.FileHandler("storage_report.log", encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ]
)
log = logging.getLogger(__name__)

# ══════════════════════════════════════════════════════════════
# CONFIGURATION
# ══════════════════════════════════════════════════════════════
CONFIG = {
    "metrics_lookback_hours"  : 24,
    "metrics_interval"        : "PT1H",
    "retry_max_attempts"      : 5,
    "retry_wait_min_seconds"  : 4,
    "retry_wait_max_seconds"  : 60,
    "target_subscriptions"    : [],          # [] = all subscriptions
    "output_csv"              : "storage_performance_report.csv",
    "checkpoint_file"         : "storage_report_checkpoint.json",
    "progress_log"            : "storage_report_progress.log",
}

# ── All output columns in exact order ────────────────────────
OUTPUT_COLUMNS = [
    "Timestamp",
    "Subscription",
    "SubscriptionId",
    "ResourceGroup",
    "StorageAccount",
    "Location",
    "SecondaryLocation",
    "SKU",
    "ReplicationType",
    "PerformanceTier",
    "Kind",
    "AccessTier",
    "DiskLayout",
    "ContainerCount",
    "BlobCount",
    "FileShareCount",
    "TableCount",
    "QueueCount",
    "UsedCapacityGB",
    "BlobCapacityGB",
    "FileCapacityGB",
    "AllocatedCapacityGB",
    "UtilizationPercent",
    "Transactions",
    "ObservedIOPS",
    "IngressGB",
    "EgressGB",
    "SuccessE2ELatencyMs",
    "SuccessServerLatencyMs",
    "AvailabilityPercent",
    "FileAvailabilityPercent",
    "QueueMessageCount",
    "TableEntityCount",
    "EncryptionEnabled",
    "MinimumTLSVersion",
    "PublicAccess",
]

# ══════════════════════════════════════════════════════════════
# CHECKPOINT MANAGER
# Resume from last saved point on restart
# ══════════════════════════════════════════════════════════════
class CheckpointManager:
    """
    Saves and loads progress so script resumes from
    the exact storage account where it stopped.

    Checkpoint file structure:
    {
        "run_id"           : "20260526_143022",
        "started_at"       : "2026-05-26 14:30:22",
        "last_updated"     : "2026-05-26 14:35:10",
        "completed_accounts": ["sub_id::rg::sa_name", ...],
        "failed_accounts"   : {"sub_id::rg::sa_name": "error msg"},
        "completed_subs"    : ["sub_id1", ...],
        "total_processed"   : 42,
        "config"            : { ... }
    }
    """

    def __init__(self, checkpoint_file):
        self.checkpoint_file  = checkpoint_file
        self.state            = self._load()

    def _load(self):
        """Load existing checkpoint or create fresh state."""
        if os.path.exists(self.checkpoint_file):
            try:
                with open(self.checkpoint_file, "r") as f:
                    state = json.load(f)
                log.info(f"✓ Checkpoint loaded: {self.checkpoint_file}")
                log.info(f"  Run ID          : {state.get('run_id')}")
                log.info(f"  Started At      : {state.get('started_at')}")
                log.info(f"  Already done    : {len(state.get('completed_accounts', []))} accounts")
                log.info(f"  Failed          : {len(state.get('failed_accounts', {}))} accounts")
                return state
            except Exception as e:
                log.warning(f"Cannot load checkpoint: {e} — starting fresh")

        return {
            "run_id"             : datetime.datetime.now().strftime("%Y%m%d_%H%M%S"),
            "started_at"         : datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "last_updated"       : "",
            "completed_accounts" : [],
            "failed_accounts"    : {},
            "completed_subs"     : [],
            "total_processed"    : 0,
            "config"             : CONFIG,
        }

    def save(self):
        """Persist current state to disk."""
        self.state["last_updated"] = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        try:
            # Write to temp file first, then rename (atomic write)
            tmp = self.checkpoint_file + ".tmp"
            with open(tmp, "w") as f:
                json.dump(self.state, f, indent=2)
            os.replace(tmp, self.checkpoint_file)
        except Exception as e:
            log.warning(f"Cannot save checkpoint: {e}")

    def is_done(self, sub_id, rg, sa_name):
        """Check if this storage account was already processed."""
        key = f"{sub_id}::{rg}::{sa_name}"
        return key in self.state["completed_accounts"]

    def mark_done(self, sub_id, rg, sa_name):
        """Mark a storage account as successfully processed."""
        key = f"{sub_id}::{rg}::{sa_name}"
        if key not in self.state["completed_accounts"]:
            self.state["completed_accounts"].append(key)
        # Remove from failed if it was retried successfully
        self.state["failed_accounts"].pop(key, None)
        self.state["total_processed"] += 1
        self.save()

    def mark_failed(self, sub_id, rg, sa_name, error_msg):
        """Record a failed storage account."""
        key = f"{sub_id}::{rg}::{sa_name}"
        self.state["failed_accounts"][key] = {
            "error"      : str(error_msg),
            "failed_at"  : datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
        }
        self.save()

    def mark_sub_done(self, sub_id):
        """Mark entire subscription as completed."""
        if sub_id not in self.state["completed_subs"]:
            self.state["completed_subs"].append(sub_id)
        self.save()

    def is_sub_done(self, sub_id):
        """Check if entire subscription already done."""
        return sub_id in self.state["completed_subs"]

    def clear(self):
        """Remove checkpoint to start fresh."""
        if os.path.exists(self.checkpoint_file):
            os.remove(self.checkpoint_file)
        self.state = self._load()
        log.info("Checkpoint cleared — starting fresh run")


# ══════════════════════════════════════════════════════════════
# CSV WRITER — Real-time append, never overwrites
# ══════════════════════════════════════════════════════════════
class CSVWriter:
    """
    Appends records to CSV immediately after each storage account.
    If file exists with matching headers → append.
    If file exists with different headers → create new file.
    If file does not exist → create with headers.
    """

    def __init__(self, filepath, columns):
        self.filepath  = filepath
        self.columns   = columns
        self._init_file()

    def _init_file(self):
        """Initialize CSV file — write header only if new file."""
        if os.path.exists(self.filepath):
            # Verify headers match
            try:
                existing = pd.read_csv(self.filepath, nrows=0)
                if list(existing.columns) == self.columns:
                    log.info(f"✓ Appending to existing CSV: {self.filepath}")
                    self.write_header = False
                    return
                else:
                    # Headers differ — create timestamped new file
                    new_name = self.filepath.replace(
                        ".csv",
                        f"_new_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"
                    )
                    log.warning(f"Header mismatch — writing to: {new_name}")
                    self.filepath     = new_name
                    self.write_header = True
            except Exception:
                self.write_header = False
        else:
            self.write_header = True

        if self.write_header:
            with open(self.filepath, "w", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=self.columns)
                writer.writeheader()
            log.info(f"✓ Created CSV: {self.filepath}")

    def write_record(self, record: dict):
        """Append a single record to CSV immediately."""
        try:
            # Ensure all columns present, fill missing with N/A
            row = {col: record.get(col, "N/A") for col in self.columns}

            with open(self.filepath, "a", newline="", encoding="utf-8-sig") as f:
                writer = csv.DictWriter(f, fieldnames=self.columns)
                writer.writerow(row)
        except Exception as e:
            log.error(f"CSV write error: {e}")

    def get_record_count(self):
        """Count records written so far."""
        try:
            df = pd.read_csv(self.filepath)
            return len(df)
        except Exception:
            return 0


# ══════════════════════════════════════════════════════════════
# RETRY DECORATOR — Wraps Azure API calls
# ══════════════════════════════════════════════════════════════
def make_retry_decorator(max_attempts=5, wait_min=4, wait_max=60):
    """Factory for retry decorator with configurable params."""
    return retry(
        reraise            = True,
        stop               = stop_after_attempt(max_attempts),
        wait               = wait_exponential(multiplier=2, min=wait_min, max=wait_max),
        retry              = retry_if_exception_type((
            HttpResponseError,
            ServiceRequestError,
            ConnectionError,
            TimeoutError,
        )),
        before_sleep        = before_sleep_log(log, logging.WARNING),
    )


# ══════════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════════

def safe_get(obj, *keys, default="N/A"):
    """Safely traverse nested object/dict."""
    try:
        val = obj
        for k in keys:
            if val is None:
                return default
            val = val.get(k) if isinstance(val, dict) else getattr(val, k, None)
        return val if val is not None else default
    except Exception:
        return default


def bytes_to_gb(value):
    """Convert bytes to GB."""
    if value is None or value == "N/A":
        return "N/A"
    try:
        result = float(value) / (1024 ** 3)
        return round(result, 4) if result > 0 else 0.0
    except Exception:
        return "N/A"


def round2(value):
    """Round to 2 decimal places."""
    if value is None or value == "N/A":
        return "N/A"
    try:
        return round(float(value), 2)
    except Exception:
        return "N/A"


def get_utilization(used_gb, allocated_gb):
    """Calculate utilization percentage."""
    try:
        u = float(used_gb)
        a = float(allocated_gb)
        if a > 0:
            return round((u / a) * 100, 2)
    except Exception:
        pass
    return "N/A"


def get_disk_layout(sku_name):
    """Return human-readable disk layout description."""
    layout_map = {
        "Standard_LRS"    : "3x Local replicas — Single datacenter (LRS)",
        "Standard_ZRS"    : "3x Zone replicas — 3 Availability Zones (ZRS)",
        "Standard_GRS"    : "3x Local + 3x Remote — 2 Regions (GRS)",
        "Standard_RAGRS"  : "3x Local + 3x Remote read-access — 2 Regions (RA-GRS)",
        "Standard_GZRS"   : "3x Zone + 3x Remote — Zone+Geo (GZRS)",
        "Standard_RAGZRS" : "3x Zone + 3x Remote read-access — Zone+Geo (RA-GZRS)",
        "Premium_LRS"     : "3x Local replicas Premium SSD — Single datacenter (Premium LRS)",
        "Premium_ZRS"     : "3x Zone replicas Premium SSD — 3 AZs (Premium ZRS)",
    }
    sku = str(sku_name or "")
    for key, desc in layout_map.items():
        if key.lower() == sku.lower():
            return desc
    return sku if sku else "N/A"


def get_replication_type(sku_name):
    """Extract replication type from SKU name."""
    sku = str(sku_name or "")
    parts = sku.split("_")
    return parts[-1] if len(parts) > 1 else sku


def get_performance_tier(sku_name):
    """Extract performance tier from SKU name."""
    sku = str(sku_name or "")
    if "Premium" in sku:
        return "Premium"
    if "Standard" in sku:
        return "Standard"
    return "N/A"


def get_public_access_status(sa):
    """Determine public access status of storage account."""
    try:
        # Check if public blob access is allowed
        allow_blob = getattr(sa, "allow_blob_public_access", None)
        network    = getattr(sa, "network_rule_set", None)

        if network:
            default_action = getattr(network, "default_action", None)
            if str(default_action).lower() == "deny":
                return "Restricted (Firewall)"

        if allow_blob is False:
            return "Disabled"
        if allow_blob is True:
            return "Enabled"

        return "Not Configured"
    except Exception:
        return "N/A"


# ══════════════════════════════════════════════════════════════
# AZURE MONITOR — Metric Fetcher with Retry
# ══════════════════════════════════════════════════════════════

def fetch_metric(monitor_client, resource_id, metric_name,
                 start_time, end_time, interval,
                 aggregation="Average", namespace=None,
                 max_attempts=5):
    """
    Fetch a single metric from Azure Monitor with retry.
    Returns numeric value or None.
    """
    retry_dec = make_retry_decorator(
        max_attempts = max_attempts,
        wait_min     = CONFIG["retry_wait_min_seconds"],
        wait_max     = CONFIG["retry_wait_max_seconds"],
    )

    @retry_dec
    def _fetch():
        kwargs = {
            "resource_uri" : resource_id,
            "timespan"     : f"{start_time.isoformat()}/{end_time.isoformat()}",
            "interval"     : interval,
            "metricnames"  : metric_name,
            "aggregation"  : aggregation,
        }
        if namespace:
            kwargs["metricnamespace"] = namespace

        response = monitor_client.metrics.list(**kwargs)
        values   = []

        for metric in response.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    v = None
                    agg_lower = aggregation.lower()
                    if agg_lower == "average" and dp.average is not None:
                        v = dp.average
                    elif agg_lower == "total" and dp.total is not None:
                        v = dp.total
                    elif agg_lower == "maximum" and dp.maximum is not None:
                        v = dp.maximum
                    elif agg_lower == "minimum" and dp.minimum is not None:
                        v = dp.minimum
                    if v is not None:
                        values.append(v)

        if not values:
            return None

        agg_lower = aggregation.lower()
        if agg_lower == "total":
            return sum(values)
        if agg_lower == "maximum":
            return max(values)
        if agg_lower == "minimum":
            return min(values)
        return sum(values) / len(values)

    try:
        return _fetch()
    except Exception as e:
        log.debug(f"Metric {metric_name} not available: {e}")
        return None


def collect_all_metrics(monitor_client, resource_id,
                        start_time, end_time, interval):
    """
    Collect all metrics for a storage account.
    Returns flat dict of metric_key → value.
    """
    m = {}

    # ── Account level ─────────────────────────────────────────
    account_metrics = [
        ("UsedCapacity",          "Total",   None),
        ("Transactions",          "Total",   None),
        ("Ingress",               "Total",   None),
        ("Egress",                "Total",   None),
        ("SuccessE2ELatency",     "Average", None),
        ("SuccessServerLatency",  "Average", None),
        ("Availability",          "Average", None),
    ]
    for name, agg, ns in account_metrics:
        m[name] = fetch_metric(
            monitor_client, resource_id, name,
            start_time, end_time, interval, agg, ns
        )

    # ── Blob service ──────────────────────────────────────────
    blob_rid = resource_id + "/blobServices/default"
    blob_ns  = "Microsoft.Storage/storageAccounts/blobServices"

    blob_metrics = [
        ("BlobCapacity",        "Average", blob_ns),
        ("BlobCount",           "Average", blob_ns),
        ("ContainerCount",      "Average", blob_ns),
        ("BlobProvisionedSize", "Average", blob_ns),
        ("Transactions",        "Total",   blob_ns),
        ("SuccessE2ELatency",   "Average", blob_ns),
    ]
    for name, agg, ns in blob_metrics:
        m[f"Blob_{name}"] = fetch_metric(
            monitor_client, blob_rid, name,
            start_time, end_time, interval, agg, ns
        )

    # ── File service ──────────────────────────────────────────
    file_rid = resource_id + "/fileServices/default"
    file_ns  = "Microsoft.Storage/storageAccounts/fileServices"

    file_metrics = [
        ("FileCapacity",           "Average", file_ns),
        ("FileCount",              "Average", file_ns),
        ("FileShareCount",         "Average", file_ns),
        ("FileShareCapacityQuota", "Average", file_ns),
        ("FileShareSnapshotCount", "Average", file_ns),
        ("Transactions",           "Total",   file_ns),
        ("SuccessE2ELatency",      "Average", file_ns),
        ("SuccessServerLatency",   "Average", file_ns),
        ("Availability",           "Average", file_ns),
    ]
    for name, agg, ns in file_metrics:
        m[f"File_{name}"] = fetch_metric(
            monitor_client, file_rid, name,
            start_time, end_time, interval, agg, ns
        )

    # ── Table service ─────────────────────────────────────────
    table_rid = resource_id + "/tableServices/default"
    table_ns  = "Microsoft.Storage/storageAccounts/tableServices"

    table_metrics = [
        ("TableCapacity",    "Average", table_ns),
        ("TableCount",       "Average", table_ns),
        ("TableEntityCount", "Average", table_ns),
    ]
    for name, agg, ns in table_metrics:
        m[f"Table_{name}"] = fetch_metric(
            monitor_client, table_rid, name,
            start_time, end_time, interval, agg, ns
        )

    # ── Queue service ─────────────────────────────────────────
    queue_rid = resource_id + "/queueServices/default"
    queue_ns  = "Microsoft.Storage/storageAccounts/queueServices"

    queue_metrics = [
        ("QueueCapacity",     "Average", queue_ns),
        ("QueueCount",        "Average", queue_ns),
        ("QueueMessageCount", "Average", queue_ns),
    ]
    for name, agg, ns in queue_metrics:
        m[f"Queue_{name}"] = fetch_metric(
            monitor_client, queue_rid, name,
            start_time, end_time, interval, agg, ns
        )

    return m


def estimate_iops(transactions, interval_hours):
    """
    Calculate observed IOPS from total transactions.
    IOPS = total transactions / time window in seconds
    """
    try:
        if transactions is not None and float(transactions) > 0:
            seconds = interval_hours * 3600
            return round(float(transactions) / seconds, 2)
    except Exception:
        pass
    return "N/A"


# ══════════════════════════════════════════════════════════════
# PROCESS SINGLE STORAGE ACCOUNT
# ══════════════════════════════════════════════════════════════

def process_storage_account(sa, sub_name, sub_id,
                             monitor_client, storage_client,
                             start_time, end_time,
                             timestamp, interval_hours):
    """
    Collect all data for one storage account.
    Returns dict matching OUTPUT_COLUMNS.
    """
    sa_name = sa.name
    sa_rg   = sa.id.split("/")[4] if sa.id else "N/A"

    # ── Basic properties ──────────────────────────────────────
    sku_name         = safe_get(sa, "sku",  "name",  default="N/A")
    kind             = safe_get(sa, "kind",          default="N/A")
    location         = safe_get(sa, "location",      default="N/A")
    access_tier      = safe_get(sa, "access_tier",   default="N/A")
    secondary_loc    = safe_get(sa, "secondary_location", default="N/A")
    replication_type = get_replication_type(sku_name)
    performance_tier = get_performance_tier(sku_name)
    disk_layout      = get_disk_layout(sku_name)

    # ── Security properties ───────────────────────────────────
    # Encryption
    try:
        enc = getattr(sa, "encryption", None)
        encryption_enabled = (
            "Enabled" if enc and getattr(enc, "services", None)
            else "N/A"
        )
    except Exception:
        encryption_enabled = "N/A"

    # Minimum TLS version
    try:
        min_tls = getattr(sa, "minimum_tls_version", None)
        minimum_tls = str(min_tls).replace("TLS1_", "TLS 1.") if min_tls else "N/A"
    except Exception:
        minimum_tls = "N/A"

    # Public access
    public_access = get_public_access_status(sa)

    # ── Collect Metrics ───────────────────────────────────────
    interval_str = CONFIG["metrics_interval"]
    metrics      = collect_all_metrics(
        monitor_client, sa.id,
        start_time, end_time, interval_str
    )

    # ── Parse values ──────────────────────────────────────────

    # Capacity
    used_cap_gb      = bytes_to_gb(metrics.get("UsedCapacity"))
    blob_cap_gb      = bytes_to_gb(metrics.get("Blob_BlobCapacity"))
    file_cap_gb      = bytes_to_gb(metrics.get("File_FileCapacity"))
    blob_prov_gb     = bytes_to_gb(metrics.get("Blob_BlobProvisionedSize"))

    # Allocated capacity
    alloc_cap_gb = blob_prov_gb
    if alloc_cap_gb == "N/A":
        if isinstance(used_cap_gb, float) and used_cap_gb > 0:
            alloc_cap_gb = round(used_cap_gb * 1.2, 4)
        else:
            alloc_cap_gb = "N/A"

    # Utilization
    util_pct = get_utilization(used_cap_gb, alloc_cap_gb)

    # Counts
    container_count   = round2(metrics.get("Blob_ContainerCount"))
    blob_count        = round2(metrics.get("Blob_BlobCount"))
    file_share_count  = round2(metrics.get("File_FileShareCount"))
    table_count       = round2(metrics.get("Table_TableCount"))
    queue_count       = round2(metrics.get("Queue_QueueCount"))
    queue_msg_count   = round2(metrics.get("Queue_QueueMessageCount"))
    table_entity_count= round2(metrics.get("Table_TableEntityCount"))

    # Transactions & IOPS
    transactions      = round2(metrics.get("Transactions"))
    observed_iops     = estimate_iops(metrics.get("Transactions"), interval_hours)

    # Throughput
    ingress_gb        = bytes_to_gb(metrics.get("Ingress"))
    egress_gb         = bytes_to_gb(metrics.get("Egress"))

    # Latency
    e2e_latency       = round2(metrics.get("SuccessE2ELatency"))
    server_latency    = round2(metrics.get("SuccessServerLatency"))

    # File availability & latency
    file_availability = round2(metrics.get("File_Availability"))

    # Account availability
    availability      = round2(metrics.get("Availability"))

    # ── Build record ──────────────────────────────────────────
    record = {
        "Timestamp"               : timestamp,
        "Subscription"            : sub_name,
        "SubscriptionId"          : sub_id,
        "ResourceGroup"           : sa_rg,
        "StorageAccount"          : sa_name,
        "Location"                : location,
        "SecondaryLocation"       : secondary_loc,
        "SKU"                     : sku_name,
        "ReplicationType"         : replication_type,
        "PerformanceTier"         : performance_tier,
        "Kind"                    : kind,
        "AccessTier"              : access_tier,
        "DiskLayout"              : disk_layout,
        "ContainerCount"          : container_count,
        "BlobCount"               : blob_count,
        "FileShareCount"          : file_share_count,
        "TableCount"              : table_count,
        "QueueCount"              : queue_count,
        "UsedCapacityGB"          : used_cap_gb,
        "BlobCapacityGB"          : blob_cap_gb,
        "FileCapacityGB"          : file_cap_gb,
        "AllocatedCapacityGB"     : alloc_cap_gb,
        "UtilizationPercent"      : util_pct,
        "Transactions"            : transactions,
        "ObservedIOPS"            : observed_iops,
        "IngressGB"               : ingress_gb,
        "EgressGB"                : egress_gb,
        "SuccessE2ELatencyMs"     : e2e_latency,
        "SuccessServerLatencyMs"  : server_latency,
        "AvailabilityPercent"     : availability,
        "FileAvailabilityPercent" : file_availability,
        "QueueMessageCount"       : queue_msg_count,
        "TableEntityCount"        : table_entity_count,
        "EncryptionEnabled"       : encryption_enabled,
        "MinimumTLSVersion"       : minimum_tls,
        "PublicAccess"            : public_access,
    }

    return record


# ══════════════════════════════════════════════════════════════
# GRACEFUL SHUTDOWN HANDLER
# Catches Ctrl+C and SIGTERM — saves checkpoint before exit
# ══════════════════════════════════════════════════════════════
_shutdown_requested = False

def setup_signal_handlers(checkpoint_mgr):
    """Register signal handlers for graceful shutdown."""

    def handle_signal(signum, frame):
        global _shutdown_requested
        log.warning(f"\n{'='*60}")
        log.warning("INTERRUPT RECEIVED — saving checkpoint...")
        log.warning("Script can be safely restarted and will resume from this point")
        log.warning(f"Checkpoint saved to: {checkpoint_mgr.checkpoint_file}")
        log.warning(f"{'='*60}")
        checkpoint_mgr.save()
        _shutdown_requested = True

    signal.signal(signal.SIGINT,  handle_signal)
    signal.signal(signal.SIGTERM, handle_signal)


# ══════════════════════════════════════════════════════════════
# MAIN FUNCTION
# ══════════════════════════════════════════════════════════════

def main():
    global _shutdown_requested

    # ── Argument parsing ──────────────────────────────────────
    parser = argparse.ArgumentParser(
        description="Azure Storage Performance & Metrics Report with Retry/Resume"
    )
    parser.add_argument("--hours",    type=int,  default=24,
                        help="Metrics lookback hours (default: 24)")
    parser.add_argument("--subs",     nargs="+", default=[],
                        help="Subscription IDs (default: all)")
    parser.add_argument("--interval", default="PT1H",
                        choices=["PT1H","PT6H","P1D"],
                        help="Metrics interval (default: PT1H)")
    parser.add_argument("--output",   default="storage_performance_report.csv",
                        help="Output CSV filename")
    parser.add_argument("--fresh",    action="store_true",
                        help="Ignore checkpoint and start fresh")
    parser.add_argument("--retry",    type=int, default=5,
                        help="Max retry attempts per API call (default: 5)")
    args = parser.parse_args()

    # Apply args to config
    CONFIG["metrics_lookback_hours"] = args.hours
    CONFIG["target_subscriptions"]   = args.subs
    CONFIG["metrics_interval"]       = args.interval
    CONFIG["output_csv"]             = args.output
    CONFIG["retry_max_attempts"]     = args.retry

    # Interval hours mapping
    interval_hours_map = {"PT1H": 1, "PT6H": 6, "P1D": 24}
    interval_hours     = interval_hours_map.get(args.interval, 1)

    # ── Print banner ──────────────────────────────────────────
    log.info("=" * 65)
    log.info("  Azure Storage Performance & Metrics Report")
    log.info("=" * 65)
    log.info(f"  Lookback Hours   : {CONFIG['metrics_lookback_hours']}")
    log.info(f"  Interval         : {CONFIG['metrics_interval']}")
    log.info(f"  Output CSV       : {CONFIG['output_csv']}")
    log.info(f"  Checkpoint File  : {CONFIG['checkpoint_file']}")
    log.info(f"  Max Retries      : {CONFIG['retry_max_attempts']}")
    log.info(f"  Fresh Start      : {args.fresh}")
    log.info("=" * 65)

    # ── Initialize checkpoint & CSV writer ────────────────────
    checkpoint = CheckpointManager(CONFIG["checkpoint_file"])
    if args.fresh:
        checkpoint.clear()

    csv_writer = CSVWriter(CONFIG["output_csv"], OUTPUT_COLUMNS)

    existing_count = csv_writer.get_record_count()
    if existing_count > 0:
        log.info(f"✓ CSV already has {existing_count} records — will append new ones")

    # ── Setup signal handlers ─────────────────────────────────
    setup_signal_handlers(checkpoint)

    # ── Authenticate ──────────────────────────────────────────
    log.info("Authenticating to Azure...")
    credential = None

    for cred_class in [AzureCliCredential, DefaultAzureCredential]:
        try:
            cred = cred_class()
            sub_client = SubscriptionClient(cred)
            # Quick test
            next(iter(sub_client.subscriptions.list()))
            credential = cred
            log.info(f"✓ Authenticated via {cred_class.__name__}")
            break
        except Exception as e:
            log.warning(f"  {cred_class.__name__} failed: {e}")

    if not credential:
        log.error("Authentication failed. Run: az login")
        sys.exit(1)

    # ── Get subscriptions ─────────────────────────────────────
    log.info("Fetching subscriptions...")
    all_subs = list(sub_client.subscriptions.list())

    if CONFIG["target_subscriptions"]:
        subscriptions = [
            s for s in all_subs
            if s.subscription_id in CONFIG["target_subscriptions"]
        ]
    else:
        subscriptions = all_subs

    log.info(f"✓ Subscriptions to process: {len(subscriptions)}")

    # ── Time range ────────────────────────────────────────────
    end_time   = datetime.datetime.utcnow()
    start_time = end_time - datetime.timedelta(hours=CONFIG["metrics_lookback_hours"])
    timestamp  = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    log.info(f"Metrics window: {start_time.strftime('%Y-%m-%d %H:%M')} → {end_time.strftime('%Y-%m-%d %H:%M')} UTC")

    # ── Stats tracking ────────────────────────────────────────
    stats = {
        "total"       : 0,
        "processed"   : 0,
        "skipped"     : 0,
        "failed"      : 0,
        "sub_count"   : 0,
    }

    # ══════════════════════════════════════════════════════════
    # SUBSCRIPTION LOOP
    # ══════════════════════════════════════════════════════════
    for sub_idx, sub in enumerate(subscriptions, 1):

        if _shutdown_requested:
            log.warning("Shutdown requested — stopping after current subscription")
            break

        sub_id   = sub.subscription_id
        sub_name = sub.display_name

        # Skip already completed subscriptions
        if checkpoint.is_sub_done(sub_id):
            log.info(f"[{sub_idx}/{len(subscriptions)}] SKIP (completed): {sub_name}")
            stats["skipped"] += 1
            continue

        log.info(f"\n[{sub_idx}/{len(subscriptions)}] Subscription: {sub_name}")
        log.info(f"  ID: {sub_id}")

        # ── Create Azure clients for this subscription ────────
        try:
            storage_client = StorageManagementClient(credential, sub_id)
            monitor_client = MonitorManagementClient(credential, sub_id)
        except Exception as e:
            log.error(f"  Cannot create clients: {e}")
            continue

        # ── List storage accounts ─────────────────────────────
        retry_dec = make_retry_decorator(
            max_attempts = CONFIG["retry_max_attempts"],
            wait_min     = CONFIG["retry_wait_min_seconds"],
            wait_max     = CONFIG["retry_wait_max_seconds"],
        )

        @retry_dec
        def list_storage_accounts():
            return list(storage_client.storage_accounts.list())

        try:
            storage_accounts = list_storage_accounts()
        except Exception as e:
            log.error(f"  Cannot list storage accounts: {e}")
            continue

        log.info(f"  Storage accounts: {len(storage_accounts)}")
        stats["total"] += len(storage_accounts)

        # ══════════════════════════════════════════════════════
        # STORAGE ACCOUNT LOOP
        # ══════════════════════════════════════════════════════
        for sa_idx, sa in enumerate(storage_accounts, 1):

            if _shutdown_requested:
                log.warning("Shutdown requested — stopping")
                break

            sa_name = sa.name
            sa_rg   = sa.id.split("/")[4] if sa.id else "N/A"

            # ── Check checkpoint — skip if already done ───────
            if checkpoint.is_done(sub_id, sa_rg, sa_name):
                log.info(f"  [{sa_idx}/{len(storage_accounts)}] SKIP (done): {sa_name}")
                stats["skipped"] += 1
                continue

            log.info(f"  [{sa_idx}/{len(storage_accounts)}] Processing: {sa_name}")

            # ── Process with retry ────────────────────────────
            record = None
            attempt = 0
            max_attempts = CONFIG["retry_max_attempts"]

            while attempt < max_attempts:
                attempt += 1
                try:
                    record = process_storage_account(
                        sa              = sa,
                        sub_name        = sub_name,
                        sub_id          = sub_id,
                        monitor_client  = monitor_client,
                        storage_client  = storage_client,
                        start_time      = start_time,
                        end_time        = end_time,
                        timestamp       = timestamp,
                        interval_hours  = interval_hours,
                    )
                    break  # Success — exit retry loop

                except HttpResponseError as e:
                    status_code = getattr(e, "status_code", 0)

                    if status_code == 429:
                        # Rate limited — wait longer
                        wait = min(CONFIG["retry_wait_max_seconds"] * attempt, 300)
                        log.warning(f"    Rate limited (429) — waiting {wait}s before retry {attempt}/{max_attempts}")
                        time.sleep(wait)
                    elif status_code in [500, 502, 503, 504]:
                        # Server error — exponential backoff
                        wait = min(CONFIG["retry_wait_min_seconds"] * (2 ** attempt), CONFIG["retry_wait_max_seconds"])
                        log.warning(f"    Server error ({status_code}) — waiting {wait}s before retry {attempt}/{max_attempts}")
                        time.sleep(wait)
                    elif status_code in [401, 403]:
                        # Auth error — no point retrying
                        log.error(f"    Auth error ({status_code}) for {sa_name}: {e}")
                        break
                    else:
                        log.warning(f"    HTTP error ({status_code}) attempt {attempt}/{max_attempts}: {e}")
                        if attempt < max_attempts:
                            time.sleep(CONFIG["retry_wait_min_seconds"] * attempt)

                except (ConnectionError, TimeoutError) as e:
                    wait = min(CONFIG["retry_wait_min_seconds"] * (2 ** attempt), CONFIG["retry_wait_max_seconds"])
                    log.warning(f"    Connection error attempt {attempt}/{max_attempts}: {e} — waiting {wait}s")
                    time.sleep(wait)

                except Exception as e:
                    log.error(f"    Unexpected error attempt {attempt}/{max_attempts}: {e}")
                    log.debug(traceback.format_exc())
                    if attempt < max_attempts:
                        time.sleep(CONFIG["retry_wait_min_seconds"])

            # ── Write result ──────────────────────────────────
            if record:
                # Write to CSV immediately
                csv_writer.write_record(record)

                # Mark as done in checkpoint
                checkpoint.mark_done(sub_id, sa_rg, sa_name)
                stats["processed"] += 1

                log.info(
                    f"    ✓ {sa_name} | "
                    f"Cap: {record['UsedCapacityGB']}GB | "
                    f"Avail: {record['AvailabilityPercent']}% | "
                    f"IOPS: {record['ObservedIOPS']} | "
                    f"E2E: {record['SuccessE2ELatencyMs']}ms | "
                    f"TLS: {record['MinimumTLSVersion']} | "
                    f"Public: {record['PublicAccess']}"
                )
            else:
                checkpoint.mark_failed(sub_id, sa_rg, sa_name,
                                       f"Failed after {max_attempts} attempts")
                stats["failed"] += 1
                log.error(f"    ✗ Failed: {sa_name} — recorded in checkpoint for review")

        # ── Mark subscription done ────────────────────────────
        if not _shutdown_requested:
            checkpoint.mark_sub_done(sub_id)
            stats["sub_count"] += 1
            log.info(f"  ✓ Subscription complete: {sub_name}\n")

    # ══════════════════════════════════════════════════════════
    # FINAL SUMMARY
    # ══════════════════════════════════════════════════════════
    log.info("\n" + "="*65)
    log.info("  COLLECTION COMPLETE")
    log.info("="*65)
    log.info(f"  Subscriptions processed : {stats['sub_count']}")
    log.info(f"  Total accounts found    : {stats['total']}")
    log.info(f"  Successfully processed  : {stats['processed']}")
    log.info(f"  Skipped (already done)  : {stats['skipped']}")
    log.info(f"  Failed                  : {stats['failed']}")
    log.info(f"  Records in CSV          : {csv_writer.get_record_count()}")
    log.info(f"  Output CSV              : {CONFIG['output_csv']}")
    log.info(f"  Checkpoint              : {CONFIG['checkpoint_file']}")
    log.info("="*65)

    # Print failed accounts if any
    if checkpoint.state["failed_accounts"]:
        log.warning("\nFailed accounts (check checkpoint file for details):")
        for key, info in checkpoint.state["failed_accounts"].items():
            log.warning(f"  {key} — {info.get('error','unknown')}")

    # Print terminal table
    try:
        df = pd.read_csv(CONFIG["output_csv"])
        if not df.empty:
            display_cols = [c for c in [
                "StorageAccount","Location","SKU","UsedCapacityGB",
                "UtilizationPercent","ObservedIOPS","SuccessE2ELatencyMs",
                "AvailabilityPercent","EncryptionEnabled","MinimumTLSVersion","PublicAccess"
            ] if c in df.columns]

            for col in ["UsedCapacityGB","UtilizationPercent",
                        "ObservedIOPS","SuccessE2ELatencyMs","AvailabilityPercent"]:
                if col in df.columns:
                    df[col] = pd.to_numeric(df[col], errors="coerce")

            print("\n" + tabulate(
                df[display_cols].head(30),
                headers=display_cols,
                tablefmt="rounded_outline",
                showindex=False,
                floatfmt=".2f",
                missingval="N/A"
            ))
    except Exception as e:
        log.warning(f"Cannot display summary table: {e}")

    # Clean checkpoint on full success
    if not _shutdown_requested and stats["failed"] == 0:
        log.info("\nAll accounts processed successfully — cleaning up checkpoint")
        checkpoint.clear()


if __name__ == "__main__":
    main()