#!/usr/bin/env python3
# ============================================================
# azure_storage_performance_report.py
# Generates comprehensive Storage Account performance &
# metrics report across multiple Azure subscriptions
# Output: CSV + Excel + Summary TXT
# Requirements: pip install azure-identity azure-mgmt-storage
#               azure-mgmt-monitor azure-mgmt-resource
#               pandas openpyxl tabulate
# ============================================================

import os
import sys
import json
import datetime
import warnings
warnings.filterwarnings("ignore")

# ── Dependency check & install ────────────────────────────────
required_packages = {
    "azure.identity"        : "azure-identity",
    "azure.mgmt.storage"    : "azure-mgmt-storage",
    "azure.mgmt.monitor"    : "azure-mgmt-monitor",
    "azure.mgmt.resource"   : "azure-mgmt-resource",
    "azure.mgmt.subscription": "azure-mgmt-subscription",
    "pandas"                : "pandas",
    "openpyxl"              : "openpyxl",
    "tabulate"              : "tabulate",
}

import importlib, subprocess
for module, package in required_packages.items():
    try:
        importlib.import_module(module)
    except ImportError:
        print(f"Installing {package}...")
        subprocess.check_call([sys.executable, "-m", "pip", "install", package, "-q"])

# ── Imports ───────────────────────────────────────────────────
from azure.identity import DefaultAzureCredential, AzureCliCredential
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.resource import ResourceManagementClient
from azure.mgmt.subscription import SubscriptionClient
from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
import pandas as pd
from tabulate import tabulate

# ══════════════════════════════════════════════════════════════
# CONFIGURATION
# ══════════════════════════════════════════════════════════════
CONFIG = {
    # Time window for metrics (hours lookback)
    "metrics_lookback_hours" : 24,

    # Metrics aggregation interval
    "metrics_interval"       : "PT1H",   # PT1H=1hr, PT6H=6hr, P1D=1day

    # Output files
    "output_csv"     : f"storage_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
    "output_excel"   : f"storage_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
    "output_summary" : f"storage_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_summary.txt",

    # Set to [] to scan ALL subscriptions
    # Or specify: ["sub-id-1", "sub-id-2"]
    "target_subscriptions"   : [],

    # Metrics to collect
    "blob_metrics"    : [
        "UsedCapacity",
        "BlobCount",
        "ContainerCount",
        "Transactions",
        "SuccessE2ELatency",
        "SuccessServerLatency",
        "Availability",
        "Ingress",
        "Egress",
    ],
    "file_metrics"    : [
        "FileShareCount",
        "FileShareCapacityQuota",
        "FileShareSnapshotCount",
        "Transactions",
        "SuccessE2ELatency",
        "SuccessServerLatency",
        "Availability",
    ],
    "table_metrics"   : ["TableCount", "TableCapacity"],
    "queue_metrics"   : ["QueueCount", "QueueCapacity", "QueueMessageCount"],
    "account_metrics" : [
        "UsedCapacity",
        "Transactions",
        "Ingress",
        "Egress",
        "SuccessE2ELatency",
        "SuccessServerLatency",
        "Availability",
    ],
}

# ══════════════════════════════════════════════════════════════
# HELPER FUNCTIONS
# ══════════════════════════════════════════════════════════════

def safe_get(obj, *keys, default="N/A"):
    """Safely traverse nested object/dict attributes."""
    try:
        val = obj
        for k in keys:
            if isinstance(val, dict):
                val = val.get(k)
            else:
                val = getattr(val, k, None)
            if val is None:
                return default
        return val if val is not None else default
    except Exception:
        return default


def bytes_to_gb(value_bytes):
    """Convert bytes to GB rounded to 2 decimal places."""
    if value_bytes is None or value_bytes == "N/A":
        return "N/A"
    try:
        return round(float(value_bytes) / (1024 ** 3), 2)
    except Exception:
        return "N/A"


def round2(value):
    """Round to 2 decimal places, return N/A for None."""
    if value is None or value == "N/A":
        return "N/A"
    try:
        return round(float(value), 2)
    except Exception:
        return "N/A"


def get_metric_value(monitor_client, resource_id, metric_name,
                     start_time, end_time, interval,
                     aggregation="Average", namespace=None):
    """
    Query a single metric from Azure Monitor.
    Returns the aggregated value or N/A.
    """
    try:
        kwargs = {
            "resource_uri"    : resource_id,
            "timespan"        : f"{start_time.isoformat()}/{end_time.isoformat()}",
            "interval"        : interval,
            "metricnames"     : metric_name,
            "aggregation"     : aggregation,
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
                        values.append(v)

        if values:
            if aggregation == "Total":
                return sum(values)
            elif aggregation == "Maximum":
                return max(values)
            elif aggregation == "Minimum":
                return min(values)
            else:
                return sum(values) / len(values)

    except Exception:
        pass

    return None


def get_all_metrics(monitor_client, resource_id,
                    start_time, end_time, interval):
    """
    Collect all storage performance metrics for a storage account.
    Returns dict of metric name → value.
    """
    metrics = {}

    # ── Account-level metrics (Microsoft.Storage/storageAccounts) ──
    account_metrics_map = {
        "UsedCapacity"         : ("Total",   None),
        "Transactions"         : ("Total",   None),
        "Ingress"              : ("Total",   None),
        "Egress"               : ("Total",   None),
        "SuccessE2ELatency"    : ("Average", None),
        "SuccessServerLatency" : ("Average", None),
        "Availability"         : ("Average", None),
    }

    for metric_name, (agg, ns) in account_metrics_map.items():
        val = get_metric_value(
            monitor_client, resource_id, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[metric_name] = val

    # ── Blob-specific metrics ─────────────────────────────────
    blob_ns = "Microsoft.Storage/storageAccounts/blobServices"
    blob_resource = resource_id + "/blobServices/default"

    blob_metrics_map = {
        "BlobCapacity"         : ("Average", blob_ns),
        "BlobCount"            : ("Average", blob_ns),
        "ContainerCount"       : ("Average", blob_ns),
        "BlobProvisionedSize"  : ("Average", blob_ns),
    }

    for metric_name, (agg, ns) in blob_metrics_map.items():
        val = get_metric_value(
            monitor_client, blob_resource, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[f"Blob_{metric_name}"] = val

    # ── File-specific metrics ─────────────────────────────────
    file_ns = "Microsoft.Storage/storageAccounts/fileServices"
    file_resource = resource_id + "/fileServices/default"

    file_metrics_map = {
        "FileCapacity"           : ("Average", file_ns),
        "FileCount"              : ("Average", file_ns),
        "FileShareCount"         : ("Average", file_ns),
        "FileShareCapacityQuota" : ("Average", file_ns),
        "FileShareSnapshotCount" : ("Average", file_ns),
        "Transactions"           : ("Total",   file_ns),
        "SuccessE2ELatency"      : ("Average", file_ns),
        "SuccessServerLatency"   : ("Average", file_ns),
        "Availability"           : ("Average", file_ns),
    }

    for metric_name, (agg, ns) in file_metrics_map.items():
        val = get_metric_value(
            monitor_client, file_resource, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[f"File_{metric_name}"] = val

    # ── Table-specific metrics ────────────────────────────────
    table_ns = "Microsoft.Storage/storageAccounts/tableServices"
    table_resource = resource_id + "/tableServices/default"

    table_metrics_map = {
        "TableCapacity" : ("Average", table_ns),
        "TableCount"    : ("Average", table_ns),
        "TableEntityCount": ("Average", table_ns),
    }

    for metric_name, (agg, ns) in table_metrics_map.items():
        val = get_metric_value(
            monitor_client, table_resource, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[f"Table_{metric_name}"] = val

    # ── Queue-specific metrics ────────────────────────────────
    queue_ns = "Microsoft.Storage/storageAccounts/queueServices"
    queue_resource = resource_id + "/queueServices/default"

    queue_metrics_map = {
        "QueueCapacity"      : ("Average", queue_ns),
        "QueueCount"         : ("Average", queue_ns),
        "QueueMessageCount"  : ("Average", queue_ns),
    }

    for metric_name, (agg, ns) in queue_metrics_map.items():
        val = get_metric_value(
            monitor_client, queue_resource, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[f"Queue_{metric_name}"] = val

    return metrics


def estimate_iops(sku_name, used_capacity_gb):
    """
    Estimate IOPS based on SKU and capacity.
    Based on Azure documented IOPS limits.
    """
    if not isinstance(used_capacity_gb, (int, float)):
        return "N/A"

    iops_table = {
        # SKU Pattern          : (Base IOPS, Per-GB IOPS, Max IOPS)
        "Premium_LRS"          : (0,    1,    100000),
        "Premium_ZRS"          : (0,    1,    100000),
        "Standard_LRS"         : (0,    0.04, 20000),
        "Standard_GRS"         : (0,    0.04, 20000),
        "Standard_RAGRS"       : (0,    0.04, 20000),
        "Standard_ZRS"         : (0,    0.04, 20000),
        "Standard_GZRS"        : (0,    0.04, 20000),
        "Standard_RAGZRS"      : (0,    0.04, 20000),
        "UltraSSD_LRS"         : (0,    2,    160000),
    }

    for pattern, (base, per_gb, max_iops) in iops_table.items():
        if pattern.lower() in str(sku_name).lower():
            estimated = int(base + (per_gb * used_capacity_gb))
            return min(estimated, max_iops)

    return "N/A"


def get_disk_layout(storage_account):
    """
    Determine disk/replication layout description.
    """
    sku_name = safe_get(storage_account, "sku", "name", default="")

    layout_map = {
        "Standard_LRS"    : "3x Local replicas (LRS) — Single datacenter",
        "Standard_ZRS"    : "3x Zone replicas (ZRS) — 3 Availability Zones",
        "Standard_GRS"    : "3x Local + 3x Remote replicas (GRS) — 2 regions",
        "Standard_RAGRS"  : "3x Local + 3x Remote read-access (RA-GRS) — 2 regions",
        "Standard_GZRS"   : "3x Zone + 3x Remote replicas (GZRS) — Zone+Geo",
        "Standard_RAGZRS" : "3x Zone + 3x Remote read-access (RA-GZRS) — Zone+Geo",
        "Premium_LRS"     : "3x Local replicas Premium SSD (LRS) — Single datacenter",
        "Premium_ZRS"     : "3x Zone replicas Premium SSD (ZRS) — 3 Availability Zones",
    }

    for key, description in layout_map.items():
        if key.lower() == str(sku_name).lower():
            return description

    return str(sku_name) if sku_name else "N/A"


def get_utilization_percent(used_gb, allocated_gb):
    """Calculate utilization percentage."""
    try:
        if (used_gb and allocated_gb and
            isinstance(used_gb, (int, float)) and
            isinstance(allocated_gb, (int, float)) and
            allocated_gb > 0):
            return round2((used_gb / allocated_gb) * 100)
    except Exception:
        pass
    return "N/A"


# ══════════════════════════════════════════════════════════════
# MAIN COLLECTION FUNCTION
# ══════════════════════════════════════════════════════════════

def collect_storage_report():
    """Main function to collect and generate storage report."""

    print("\n" + "="*60)
    print("  Azure Storage Performance & Metrics Report")
    print("="*60)
    print(f"  Metrics Window : Last {CONFIG['metrics_lookback_hours']} hours")
    print(f"  Interval       : {CONFIG['metrics_interval']}")
    print(f"  Started At     : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*60 + "\n")

    # ── Authenticate ──────────────────────────────────────────
    print("Authenticating to Azure...")
    try:
        credential = AzureCliCredential()
        # Quick test
        sub_client = SubscriptionClient(credential)
        list(sub_client.subscriptions.list())
        print("✓ Authenticated via Azure CLI\n")
    except Exception:
        try:
            credential = DefaultAzureCredential()
            sub_client = SubscriptionClient(credential)
            list(sub_client.subscriptions.list())
            print("✓ Authenticated via DefaultAzureCredential\n")
        except Exception as e:
            print(f"✗ Authentication failed: {e}")
            print("  Run: az login")
            sys.exit(1)

    # ── Get Subscriptions ─────────────────────────────────────
    print("Fetching subscriptions...")
    all_subs = list(sub_client.subscriptions.list())

    if CONFIG["target_subscriptions"]:
        subscriptions = [
            s for s in all_subs
            if s.subscription_id in CONFIG["target_subscriptions"]
        ]
    else:
        subscriptions = all_subs

    print(f"✓ Processing {len(subscriptions)} subscription(s)\n")

    # ── Time window for metrics ───────────────────────────────
    end_time   = datetime.datetime.utcnow()
    start_time = end_time - datetime.timedelta(hours=CONFIG["metrics_lookback_hours"])

    print(f"Metrics time range:")
    print(f"  From : {start_time.strftime('%Y-%m-%d %H:%M:%S')} UTC")
    print(f"  To   : {end_time.strftime('%Y-%m-%d %H:%M:%S')} UTC\n")

    # ── Results collector ─────────────────────────────────────
    all_records = []
    timestamp   = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")

    # ══════════════════════════════════════════════════════════
    # LOOP: Each Subscription
    # ══════════════════════════════════════════════════════════
    for sub_idx, sub in enumerate(subscriptions, 1):

        sub_id   = sub.subscription_id
        sub_name = sub.display_name

        print(f"[{sub_idx}/{len(subscriptions)}] Subscription: {sub_name}")
        print(f"  ID: {sub_id}")

        try:
            storage_client = StorageManagementClient(credential, sub_id)
            monitor_client = MonitorManagementClient(credential, sub_id)
        except Exception as e:
            print(f"  ✗ Cannot create clients: {e}\n")
            continue

        # ── List all storage accounts ─────────────────────────
        try:
            storage_accounts = list(storage_client.storage_accounts.list())
        except Exception as e:
            print(f"  ✗ Cannot list storage accounts: {e}\n")
            continue

        print(f"  Storage Accounts found: {len(storage_accounts)}")

        # ── Process each storage account ──────────────────────
        for sa_idx, sa in enumerate(storage_accounts, 1):

            sa_name = sa.name
            sa_rg   = sa.id.split("/")[4] if sa.id else "N/A"

            print(f"\n  [{sa_idx}/{len(storage_accounts)}] {sa_name}")
            print(f"    RG       : {sa_rg}")
            print(f"    Location : {safe_get(sa, 'location', default='N/A')}")

            # ── Basic storage account properties ──────────────
            sku_name        = safe_get(sa, "sku",  "name",  default="N/A")
            sku_tier        = safe_get(sa, "sku",  "tier",  default="N/A")
            kind            = safe_get(sa, "kind",          default="N/A")
            location        = safe_get(sa, "location",      default="N/A")
            access_tier     = safe_get(sa, "access_tier",   default="N/A")

            # Secondary location
            secondary_loc   = safe_get(sa, "secondary_location", default="N/A")

            # Replication type (extract from SKU name)
            replication_type = "N/A"
            if sku_name != "N/A":
                parts = str(sku_name).split("_")
                replication_type = parts[-1] if len(parts) > 1 else sku_name

            # Performance tier
            performance_tier = "N/A"
            if sku_name != "N/A":
                if "Premium" in str(sku_name):
                    performance_tier = "Premium"
                elif "Standard" in str(sku_name):
                    performance_tier = "Standard"

            # Disk layout description
            disk_layout = get_disk_layout(sa)

            # ── Collect Metrics ────────────────────────────────
            print(f"    Collecting metrics...")
            try:
                metrics = get_all_metrics(
                    monitor_client, sa.id,
                    start_time, end_time,
                    CONFIG["metrics_interval"]
                )
            except Exception as e:
                print(f"    ✗ Metrics error: {e}")
                metrics = {}

            # ── Parse Metric Values ────────────────────────────

            # Capacity
            used_cap_bytes      = metrics.get("UsedCapacity")
            blob_cap_bytes      = metrics.get("Blob_BlobCapacity")
            file_cap_bytes      = metrics.get("File_FileCapacity")
            blob_prov_bytes     = metrics.get("Blob_BlobProvisionedSize")

            used_capacity_gb    = bytes_to_gb(used_cap_bytes)
            blob_capacity_gb    = bytes_to_gb(blob_cap_bytes)
            file_capacity_gb    = bytes_to_gb(file_cap_bytes)

            # Allocated / Provisioned capacity
            allocated_cap_gb    = bytes_to_gb(blob_prov_bytes)
            if allocated_cap_gb == "N/A" and isinstance(used_capacity_gb, float):
                # Estimate: used + 20% headroom
                allocated_cap_gb = round2(used_capacity_gb * 1.2)

            # Utilization
            util_pct = get_utilization_percent(used_capacity_gb, allocated_cap_gb)

            # Counts
            blob_count          = round2(metrics.get("Blob_BlobCount"))
            container_count     = round2(metrics.get("Blob_ContainerCount"))
            file_share_count    = round2(metrics.get("File_FileShareCount"))
            file_share_quota    = bytes_to_gb(metrics.get("File_FileShareCapacityQuota"))
            file_snapshot_count = round2(metrics.get("File_FileShareSnapshotCount"))
            table_count         = round2(metrics.get("Table_TableCount"))
            table_capacity_gb   = bytes_to_gb(metrics.get("Table_TableCapacity"))
            table_entity_count  = round2(metrics.get("Table_TableEntityCount"))
            queue_count         = round2(metrics.get("Queue_QueueCount"))
            queue_msg_count     = round2(metrics.get("Queue_QueueMessageCount"))
            queue_cap_bytes     = bytes_to_gb(metrics.get("Queue_QueueCapacity"))

            # Transaction / IO
            transactions        = round2(metrics.get("Transactions"))
            ingress_bytes       = metrics.get("Ingress")
            egress_bytes        = metrics.get("Egress")
            ingress_gb          = bytes_to_gb(ingress_bytes)
            egress_gb           = bytes_to_gb(egress_bytes)

            # Latency
            e2e_latency_ms      = round2(metrics.get("SuccessE2ELatency"))
            server_latency_ms   = round2(metrics.get("SuccessServerLatency"))

            # File service latency
            file_e2e_latency    = round2(metrics.get("File_SuccessE2ELatency"))
            file_server_latency = round2(metrics.get("File_SuccessServerLatency"))

            # Availability
            availability_pct    = round2(metrics.get("Availability"))
            file_availability   = round2(metrics.get("File_Availability"))

            # IOPS estimate
            estimated_iops = estimate_iops(sku_name, used_capacity_gb)

            # ── Build record ───────────────────────────────────
            record = {
                # ── Identity ──────────────────────────────────
                "Timestamp"                  : timestamp,
                "Subscription"               : sub_name,
                "SubscriptionId"             : sub_id,
                "ResourceGroup"              : sa_rg,
                "StorageAccount"             : sa_name,
                "Location"                   : location,
                "SecondaryLocation"          : secondary_loc,

                # ── Configuration ─────────────────────────────
                "SKU"                        : sku_name,
                "ReplicationType"            : replication_type,
                "PerformanceTier"            : performance_tier,
                "Kind"                       : kind,
                "AccessTier"                 : access_tier,
                "DiskLayout"                 : disk_layout,

                # ── Resource Counts ───────────────────────────
                "ContainerCount"             : container_count,
                "BlobCount"                  : blob_count,
                "FileShareCount"             : file_share_count,
                "FileShareCapacityQuotaGB"   : file_share_quota,
                "FileShareSnapshotCount"     : file_snapshot_count,
                "TableCount"                 : table_count,
                "TableCapacityGB"            : table_capacity_gb,
                "TableEntityCount"           : table_entity_count,
                "QueueCount"                 : queue_count,
                "QueueMessageCount"          : queue_msg_count,
                "QueueCapacityGB"            : queue_cap_bytes,

                # ── Capacity ──────────────────────────────────
                "UsedCapacityGB"             : used_capacity_gb,
                "BlobCapacityGB"             : blob_capacity_gb,
                "FileCapacityGB"             : file_capacity_gb,
                "AllocatedCapacityGB"        : allocated_cap_gb,
                "UtilizationPercent"         : util_pct,

                # ── Throughput ────────────────────────────────
                "IngressGB"                  : ingress_gb,
                "EgressGB"                   : egress_gb,

                # ── Transactions & IOPS ───────────────────────
                "Transactions"               : transactions,
                "EstimatedIOPS"              : estimated_iops,

                # ── Latency ───────────────────────────────────
                "SuccessE2ELatencyMs"        : e2e_latency_ms,
                "SuccessServerLatencyMs"     : server_latency_ms,
                "FileSuccessE2ELatencyMs"    : file_e2e_latency,
                "FileSuccessServerLatencyMs" : file_server_latency,

                # ── Availability ──────────────────────────────
                "AvailabilityPercent"        : availability_pct,
                "FileAvailabilityPercent"    : file_availability,
            }

            all_records.append(record)

            # ── Terminal quick view ────────────────────────────
            print(f"    Used Cap   : {used_capacity_gb} GB")
            print(f"    Blobs      : {blob_count}   Containers: {container_count}")
            print(f"    Shares     : {file_share_count}   Tables: {table_count}   Queues: {queue_count}")
            print(f"    Latency    : E2E={e2e_latency_ms}ms  Server={server_latency_ms}ms")
            print(f"    Avail      : {availability_pct}%")
            print(f"    Trans      : {transactions}   Est IOPS: {estimated_iops}")
            print(f"    IOPS Layout: {disk_layout}")

        print(f"\n  ✓ Completed subscription: {sub_name}\n")

    # ══════════════════════════════════════════════════════════
    # EXPORT RESULTS
    # ══════════════════════════════════════════════════════════
    if not all_records:
        print("No data collected. Check permissions and subscriptions.")
        return

    print("="*60)
    print("Exporting results...")
    print("="*60)

    df = pd.DataFrame(all_records)

    # ── Export CSV ─────────────────────────────────────────────
    df.to_csv(CONFIG["output_csv"], index=False, encoding="utf-8-sig")
    print(f"✓ CSV     : {CONFIG['output_csv']}")

    # ── Export Excel with formatting ───────────────────────────
    export_excel(df, CONFIG["output_excel"])
    print(f"✓ Excel   : {CONFIG['output_excel']}")

    # ── Export Summary TXT ────────────────────────────────────
    export_summary(df, CONFIG["output_summary"], CONFIG["metrics_lookback_hours"])
    print(f"✓ Summary : {CONFIG['output_summary']}")

    # ── Print terminal summary ─────────────────────────────────
    print_terminal_summary(df)

    return df


# ══════════════════════════════════════════════════════════════
# EXCEL EXPORT WITH FORMATTING
# ══════════════════════════════════════════════════════════════

def export_excel(df, filepath):
    """Export DataFrame to formatted Excel workbook."""
    try:
        from openpyxl import Workbook
        from openpyxl.styles import (
            Font, PatternFill, Alignment,
            Border, Side, numbers
        )
        from openpyxl.utils import get_column_letter
        from openpyxl.utils.dataframe import dataframe_to_rows
        from openpyxl.formatting.rule import ColorScaleRule, DataBarRule

        wb = Workbook()

        # ── Sheet 1: Full Report ──────────────────────────────
        ws_main = wb.active
        ws_main.title = "Storage Report"

        # Header style
        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        hdr_align= Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin     = Side(style="thin", color="CCCCCC")
        border   = Border(left=thin, right=thin, top=thin, bottom=thin)

        # Alternating row fills
        fill_even = PatternFill("solid", fgColor="EBF3FF")
        fill_odd  = PatternFill("solid", fgColor="FFFFFF")

        # Write data
        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_main.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border

                if r_idx == 1:
                    # Header row
                    cell.font      = hdr_font
                    cell.fill      = hdr_fill
                    cell.alignment = hdr_align
                else:
                    # Data rows
                    cell.font      = Font(name="Calibri", size=10)
                    cell.fill      = fill_even if r_idx % 2 == 0 else fill_odd
                    cell.alignment = Alignment(horizontal="center", vertical="center")

                    # Highlight high utilization
                    col_name = df.columns[c_idx - 1]
                    if col_name == "UtilizationPercent" and isinstance(value, (int, float)):
                        if value >= 90:
                            cell.fill = PatternFill("solid", fgColor="FF0000")
                            cell.font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
                        elif value >= 70:
                            cell.fill = PatternFill("solid", fgColor="FFA500")
                        elif value >= 50:
                            cell.fill = PatternFill("solid", fgColor="FFFF00")

                    # Highlight low availability
                    if col_name == "AvailabilityPercent" and isinstance(value, (int, float)):
                        if value < 99:
                            cell.fill = PatternFill("solid", fgColor="FF6B6B")
                            cell.font = Font(name="Calibri", size=10, bold=True)

                    # Highlight high latency
                    if col_name == "SuccessE2ELatencyMs" and isinstance(value, (int, float)):
                        if value > 1000:
                            cell.fill = PatternFill("solid", fgColor="FFB3B3")

        # Auto-fit column widths
        for col in ws_main.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                try:
                    max_len = max(max_len, len(str(cell.value or "")))
                except Exception:
                    pass
            ws_main.column_dimensions[col_letter].width = min(max_len + 4, 40)

        # Freeze top row
        ws_main.freeze_panes = "A2"

        # ── Sheet 2: Capacity Summary ─────────────────────────
        ws_cap = wb.create_sheet("Capacity Summary")
        cap_cols = ["Subscription","StorageAccount","Location","SKU",
                    "UsedCapacityGB","BlobCapacityGB","FileCapacityGB",
                    "AllocatedCapacityGB","UtilizationPercent","EstimatedIOPS"]

        cap_df = df[[c for c in cap_cols if c in df.columns]].copy()
        cap_df = cap_df.sort_values("UsedCapacityGB", ascending=False, na_position="last")

        for r_idx, row in enumerate(dataframe_to_rows(cap_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_cap.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = hdr_align
                else:
                    cell.font = Font(name="Calibri", size=10)
                    cell.alignment = Alignment(horizontal="center")

        ws_cap.freeze_panes = "A2"
        for col in ws_cap.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws_cap.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 35)

        # ── Sheet 3: Performance Summary ──────────────────────
        ws_perf = wb.create_sheet("Performance")
        perf_cols = ["Subscription","StorageAccount","Location",
                     "Transactions","EstimatedIOPS",
                     "SuccessE2ELatencyMs","SuccessServerLatencyMs",
                     "AvailabilityPercent","IngressGB","EgressGB","DiskLayout"]

        perf_df = df[[c for c in perf_cols if c in df.columns]].copy()

        for r_idx, row in enumerate(dataframe_to_rows(perf_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_perf.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = hdr_align
                else:
                    cell.font = Font(name="Calibri", size=10)
                    cell.alignment = Alignment(horizontal="center")

        ws_perf.freeze_panes = "A2"
        for col in ws_perf.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws_perf.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 45)

        # ── Sheet 4: Resource Counts ───────────────────────────
        ws_cnt = wb.create_sheet("Resource Counts")
        cnt_cols = ["Subscription","StorageAccount","ResourceGroup",
                    "ContainerCount","BlobCount","FileShareCount",
                    "TableCount","QueueCount","QueueMessageCount"]

        cnt_df = df[[c for c in cnt_cols if c in df.columns]].copy()

        for r_idx, row in enumerate(dataframe_to_rows(cnt_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_cnt.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font; cell.fill = hdr_fill; cell.alignment = hdr_align
                else:
                    cell.font = Font(name="Calibri", size=10)
                    cell.alignment = Alignment(horizontal="center")

        ws_cnt.freeze_panes = "A2"
        for col in ws_cnt.columns:
            max_len = max((len(str(c.value or "")) for c in col), default=10)
            ws_cnt.column_dimensions[get_column_letter(col[0].column)].width = min(max_len + 4, 30)

        wb.save(filepath)

    except Exception as e:
        print(f"  ⚠ Excel export error: {e}")
        df.to_csv(filepath.replace(".xlsx", "_fallback.csv"), index=False)


# ══════════════════════════════════════════════════════════════
# SUMMARY TEXT EXPORT
# ══════════════════════════════════════════════════════════════

def export_summary(df, filepath, lookback_hours):
    """Generate detailed text summary report."""

    numeric_cols = [
        "UsedCapacityGB","AllocatedCapacityGB","UtilizationPercent",
        "Transactions","EstimatedIOPS","SuccessE2ELatencyMs",
        "SuccessServerLatencyMs","AvailabilityPercent","IngressGB","EgressGB"
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    total_accounts    = len(df)
    total_capacity_gb = df["UsedCapacityGB"].sum() if "UsedCapacityGB" in df.columns else 0
    avg_availability  = df["AvailabilityPercent"].mean() if "AvailabilityPercent" in df.columns else 0
    avg_e2e_latency   = df["SuccessE2ELatencyMs"].mean() if "SuccessE2ELatencyMs" in df.columns else 0
    total_trans       = df["Transactions"].sum() if "Transactions" in df.columns else 0

    summary_lines = [
        "=" * 70,
        "  AZURE STORAGE PERFORMANCE & METRICS REPORT — SUMMARY",
        "=" * 70,
        f"  Generated At     : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}",
        f"  Metrics Window   : Last {lookback_hours} hours",
        "",
        "-" * 70,
        "  OVERVIEW",
        "-" * 70,
        f"  Total Storage Accounts : {total_accounts}",
        f"  Total Used Capacity    : {round(total_capacity_gb, 2)} GB",
        f"  Avg Availability       : {round(avg_availability, 2)}%",
        f"  Avg E2E Latency        : {round(avg_e2e_latency, 2)} ms",
        f"  Total Transactions     : {int(total_trans):,}",
        "",
        "-" * 70,
        "  SKU / REPLICATION BREAKDOWN",
        "-" * 70,
    ]

    if "SKU" in df.columns:
        sku_grp = df.groupby("SKU").agg(
            Count=("StorageAccount","count"),
            TotalCapGB=("UsedCapacityGB","sum")
        ).reset_index()
        for _, r in sku_grp.iterrows():
            summary_lines.append(
                f"  {str(r['SKU']).ljust(25)} : "
                f"{int(r['Count'])} accounts, "
                f"{round(r['TotalCapGB'],2)} GB"
            )

    summary_lines += [
        "",
        "-" * 70,
        "  TOP 10 BY USED CAPACITY",
        "-" * 70,
    ]

    if "UsedCapacityGB" in df.columns:
        top_cap = df.nlargest(10, "UsedCapacityGB")[
            ["StorageAccount","Subscription","UsedCapacityGB","UtilizationPercent"]
        ]
        for _, r in top_cap.iterrows():
            summary_lines.append(
                f"  {str(r['StorageAccount']).ljust(35)} "
                f"{round(r['UsedCapacityGB'],2):>10} GB   "
                f"Util: {r['UtilizationPercent']}%"
            )

    summary_lines += [
        "",
        "-" * 70,
        "  HIGH LATENCY ACCOUNTS (E2E > 500ms)",
        "-" * 70,
    ]

    if "SuccessE2ELatencyMs" in df.columns:
        high_lat = df[df["SuccessE2ELatencyMs"] > 500].sort_values(
            "SuccessE2ELatencyMs", ascending=False
        )
        if len(high_lat) > 0:
            for _, r in high_lat.iterrows():
                summary_lines.append(
                    f"  {str(r['StorageAccount']).ljust(35)} "
                    f"E2E: {r['SuccessE2ELatencyMs']}ms   "
                    f"Server: {r['SuccessServerLatencyMs']}ms"
                )
        else:
            summary_lines.append("  None — all accounts within normal latency range")

    summary_lines += [
        "",
        "-" * 70,
        "  LOW AVAILABILITY ACCOUNTS (< 99.9%)",
        "-" * 70,
    ]

    if "AvailabilityPercent" in df.columns:
        low_avail = df[df["AvailabilityPercent"] < 99.9].sort_values("AvailabilityPercent")
        if len(low_avail) > 0:
            for _, r in low_avail.iterrows():
                summary_lines.append(
                    f"  {str(r['StorageAccount']).ljust(35)} "
                    f"Availability: {r['AvailabilityPercent']}%"
                )
        else:
            summary_lines.append("  None — all accounts at 99.9%+ availability")

    summary_lines += [
        "",
        "-" * 70,
        "  IOPS & DISK LAYOUT SUMMARY",
        "-" * 70,
    ]

    if "DiskLayout" in df.columns:
        layout_grp = df.groupby("DiskLayout").agg(
            Count=("StorageAccount","count")
        ).reset_index()
        for _, r in layout_grp.iterrows():
            summary_lines.append(f"  {int(r['Count'])}x  {r['DiskLayout']}")

    summary_lines += [
        "",
        "=" * 70,
        f"  Output CSV   : {CONFIG['output_csv']}",
        f"  Output Excel : {CONFIG['output_excel']}",
        "=" * 70,
    ]

    with open(filepath, "w", encoding="utf-8") as f:
        f.write("\n".join(summary_lines))


# ══════════════════════════════════════════════════════════════
# TERMINAL SUMMARY PRINT
# ══════════════════════════════════════════════════════════════

def print_terminal_summary(df):
    """Print a concise summary table to terminal."""

    print("\n" + "="*60)
    print("  REPORT SUMMARY")
    print("="*60)

    display_cols = [
        "StorageAccount", "Location", "SKU",
        "UsedCapacityGB", "UtilizationPercent",
        "SuccessE2ELatencyMs", "AvailabilityPercent",
        "EstimatedIOPS"
    ]
    display_cols = [c for c in display_cols if c in df.columns]

    for col in ["UsedCapacityGB","UtilizationPercent",
                "SuccessE2ELatencyMs","AvailabilityPercent"]:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    print(tabulate(
        df[display_cols].head(30),
        headers=display_cols,
        tablefmt="rounded_outline",
        showindex=False,
        floatfmt=".2f"
    ))

    print(f"\n  Total accounts : {len(df)}")
    print(f"  Total capacity : {round(df['UsedCapacityGB'].sum(), 2)} GB")
    print("="*60 + "\n")


# ══════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":

    import argparse
    parser = argparse.ArgumentParser(
        description="Azure Storage Performance & Metrics Report"
    )
    parser.add_argument(
        "--hours",  type=int, default=24,
        help="Lookback hours for metrics (default: 24)"
    )
    parser.add_argument(
        "--subs", nargs="+", default=[],
        help="Subscription IDs to scan (default: all)"
    )
    parser.add_argument(
        "--interval", default="PT1H",
        choices=["PT1H","PT6H","P1D"],
        help="Metrics aggregation interval"
    )
    args = parser.parse_args()

    CONFIG["metrics_lookback_hours"] = args.hours
    CONFIG["target_subscriptions"]   = args.subs
    CONFIG["metrics_interval"]       = args.interval

    collect_storage_report()