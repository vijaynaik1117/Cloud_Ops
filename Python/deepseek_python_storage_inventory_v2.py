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
import pickle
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
    
    # Checkpoint file (stores progress)
    "checkpoint_file": "storage_report_checkpoint.pkl",

    # Set to [] to scan ALL subscriptions
    # Or specify: ["sub-id-1", "sub-id-2"]
    "target_subscriptions"   : [],

    # Resume mode flag (set via command line)
    "resume_mode"            : False,
}

# ══════════════════════════════════════════════════════════════
# CHECKPOINT MANAGEMENT
# ══════════════════════════════════════════════════════════════

class CheckpointManager:
    """Manages checkpoint saving and loading for resume capability."""
    
    def __init__(self, checkpoint_file):
        self.checkpoint_file = checkpoint_file
        self.checkpoint_data = {
            "completed_subscriptions": [],      # List of subscription IDs completed
            "completed_accounts": {},           # {subscription_id: [account_names]}
            "last_updated": None,
            "total_records_collected": 0,
            "all_records": []                   # Collected records so far
        }
    
    def load(self):
        """Load checkpoint from file if it exists."""
        if os.path.exists(self.checkpoint_file):
            try:
                with open(self.checkpoint_file, 'rb') as f:
                    self.checkpoint_data = pickle.load(f)
                print(f"✓ Checkpoint loaded: {len(self.checkpoint_data['completed_subscriptions'])} subscriptions completed, "
                      f"{self.checkpoint_data['total_records_collected']} records collected")
                return True
            except Exception as e:
                print(f"⚠ Failed to load checkpoint: {e}")
                return False
        return False
    
    def save(self):
        """Save current checkpoint to file."""
        try:
            self.checkpoint_data["last_updated"] = datetime.datetime.now().isoformat()
            with open(self.checkpoint_file, 'wb') as f:
                pickle.dump(self.checkpoint_data, f)
            return True
        except Exception as e:
            print(f"⚠ Failed to save checkpoint: {e}")
            return False
    
    def mark_subscription_completed(self, subscription_id, subscription_name):
        """Mark a subscription as fully processed."""
        if subscription_id not in self.checkpoint_data["completed_subscriptions"]:
            self.checkpoint_data["completed_subscriptions"].append(subscription_id)
        self.save()
    
    def is_subscription_completed(self, subscription_id):
        """Check if a subscription has been completed."""
        return subscription_id in self.checkpoint_data["completed_subscriptions"]
    
    def mark_account_completed(self, subscription_id, account_name):
        """Mark a specific storage account as completed."""
        if subscription_id not in self.checkpoint_data["completed_accounts"]:
            self.checkpoint_data["completed_accounts"][subscription_id] = []
        if account_name not in self.checkpoint_data["completed_accounts"][subscription_id]:
            self.checkpoint_data["completed_accounts"][subscription_id].append(account_name)
        self.save()
    
    def is_account_completed(self, subscription_id, account_name):
        """Check if a specific storage account has been completed."""
        if subscription_id in self.checkpoint_data["completed_accounts"]:
            return account_name in self.checkpoint_data["completed_accounts"][subscription_id]
        return False
    
    def add_records(self, records):
        """Add collected records to checkpoint and save."""
        self.checkpoint_data["all_records"].extend(records)
        self.checkpoint_data["total_records_collected"] = len(self.checkpoint_data["all_records"])
        self.save()
    
    def get_collected_records(self):
        """Get all records collected so far."""
        return self.checkpoint_data["all_records"]
    
    def clear(self):
        """Clear checkpoint file (on successful completion)."""
        if os.path.exists(self.checkpoint_file):
            try:
                os.remove(self.checkpoint_file)
                print("✓ Checkpoint file cleared")
            except Exception as e:
                print(f"⚠ Failed to clear checkpoint: {e}")
    
    def get_progress_summary(self):
        """Get a summary of current progress."""
        completed_subs = len(self.checkpoint_data["completed_subscriptions"])
        total_accounts_completed = sum(len(accounts) for accounts in self.checkpoint_data["completed_accounts"].values())
        return {
            "completed_subscriptions": completed_subs,
            "completed_accounts": total_accounts_completed,
            "total_records": self.checkpoint_data["total_records_collected"]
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


def bytes_to_mb(value_bytes):
    """Convert bytes to MB rounded to 2 decimal places."""
    if value_bytes is None or value_bytes == "N/A":
        return "N/A"
    try:
        return round(float(value_bytes) / (1024 ** 2), 2)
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


def safe_numeric(value):
    """Safely convert value to float, return 0 if not possible."""
    if value is None or value == "N/A":
        return 0
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0

def safe_int(value):
    """Safely convert value to int, return 0 if not possible."""
    if value is None or value == "N/A":
        return 0
    try:
        return int(float(value))
    except (ValueError, TypeError):
        return 0


def get_metric_value(monitor_client, resource_id, metric_name,
                     start_time, end_time, interval,
                     aggregation="Average", namespace=None, filter_str=None):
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
        if filter_str:
            kwargs["filter"] = filter_str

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


def get_transactions_by_response_type(monitor_client, resource_id,
                                       start_time, end_time, interval,
                                       response_type):
    """Get transaction count filtered by ResponseType."""
    filter_str = f"ResponseType eq '{response_type}'"
    return get_metric_value(
        monitor_client, resource_id, "Transactions",
        start_time, end_time, interval, "Total", None, filter_str
    )


def get_all_metrics(monitor_client, resource_id,
                    start_time, end_time, interval):
    """
    Collect all storage performance metrics for a storage account.
    Returns dict of metric name → value.
    """
    metrics = {}

    # ── Account-level metrics (Microsoft.Storage/storageAccounts) ──
    account_metrics_map = {
        "UsedCapacity"              : ("Average", None),
        "Transactions"              : ("Total",   None),
        "Ingress"                   : ("Total",   None),
        "Egress"                    : ("Total",   None),
        "SuccessE2ELatency"         : ("Average", None),
        "SuccessServerLatency"      : ("Average", None),
        "Availability"              : ("Average", None),
        "ReplicationLagSeconds"     : ("Average", None),
        "PendingBytesForReplication": ("Total",   None),
        "PendingOperationsForReplication": ("Total", None),
    }

    for metric_name, (agg, ns) in account_metrics_map.items():
        val = get_metric_value(
            monitor_client, resource_id, metric_name,
            start_time, end_time, interval, agg, ns
        )
        metrics[metric_name] = val

    # ── Transactions by Response Type (Throttling & Errors) ──
    throttle_metrics = {
        "Throttle_ClientAccountRequest": "ClientAccountRequestThrottlingError",
        "Throttle_ClientAccountBandwidth": "ClientAccountBandwidthThrottlingError",
        "Error_ServerBusy": "ServerBusyError",
        "Error_ServerTimeout": "ServerTimeoutError",
        "Error_Authentication": "AuthenticationError",
        "Error_Authorization": "AuthorizationError",
        "Error_Network": "NetworkError",
        "Error_ClientTimeout": "ClientTimeoutError",
    }

    for metric_key, response_type in throttle_metrics.items():
        val = get_transactions_by_response_type(
            monitor_client, resource_id, start_time, end_time, interval, response_type
        )
        metrics[metric_key] = val

    # ── Blob-specific metrics ─────────────────────────────────
    blob_ns = "Microsoft.Storage/storageAccounts/blobServices"
    blob_resource = resource_id + "/blobServices/default"

    blob_metrics_map = {
        "BlobCapacity"              : ("Average", blob_ns),
        "BlobCount"                 : ("Average", blob_ns),
        "ContainerCount"            : ("Average", blob_ns),
        "BlobProvisionedSize"       : ("Average", blob_ns),
        "IndexCapacity"             : ("Average", blob_ns),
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
        "FileCapacity"              : ("Average", file_ns),
        "FileCount"                 : ("Average", file_ns),
        "FileShareCount"            : ("Average", file_ns),
        "FileShareCapacityQuota"    : ("Average", file_ns),
        "FileShareSnapshotCount"    : ("Average", file_ns),
        "FileShareSnapshotSize"     : ("Average", file_ns),
        "Transactions"              : ("Total",   file_ns),
        "SuccessE2ELatency"         : ("Average", file_ns),
        "SuccessServerLatency"      : ("Average", file_ns),
        "Availability"              : ("Average", file_ns),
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
        "TableCapacity"     : ("Average", table_ns),
        "TableCount"        : ("Average", table_ns),
        "TableEntityCount"  : ("Average", table_ns),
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

    if "PremiumV2" in str(sku_name):
        base_iops = 3000
        if used_capacity_gb > 6:
            extra_iops = (used_capacity_gb - 6) * 500
        else:
            extra_iops = 0
        return min(base_iops + extra_iops, 80000)

    iops_table = {
        "Premium_LRS"          : (0,    1,    100000),
        "Premium_ZRS"          : (0,    1,    100000),
        "Standard_LRS"         : (0,    0.04, 20000),
        "Standard_GRS"         : (0,    0.04, 20000),
        "Standard_RAGRS"       : (0,    0.04, 20000),
        "Standard_ZRS"         : (0,    0.04, 20000),
        "Standard_GZRS"        : (0,    0.04, 20000),
        "Standard_RAGZRS"      : (0,    0.04, 20000),
        "StandardV2_LRS"       : (0,    0.04, 20000),
        "StandardV2_GRS"       : (0,    0.04, 20000),
    }

    for pattern, (base, per_gb, max_iops) in iops_table.items():
        if pattern.lower() in str(sku_name).lower():
            estimated = int(base + (per_gb * used_capacity_gb))
            return min(estimated, max_iops)

    return "N/A"


def get_throughput_limits(sku_name):
    """Get throughput limits based on SKU."""
    if not sku_name or sku_name == "N/A":
        return "N/A", "N/A"
    
    sku_str = str(sku_name).upper()
    
    if "PREMIUM" in sku_str:
        if "V2" in sku_str:
            return "125 MB/s baseline, up to 2,000 MB/s", "50 Gbps total"
        else:
            return "Up to 100,000 IOPS, 50 Gbps total", "50 Gbps total"
    else:
        if "ZRS" in sku_str or "GZRS" in sku_str:
            return "Up to 25 Gbps ingress, 50 Gbps egress", "Up to 25 Gbps ingress, 50 Gbps egress"
        else:
            return "Up to 25 Gbps ingress, 50 Gbps egress", "Up to 25 Gbps ingress, 50 Gbps egress"


def get_disk_layout(storage_account):
    """Determine disk/replication layout description."""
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
        "PremiumV2_LRS"   : "Local redundant Premium SSD v2 — Single datacenter",
        "PremiumV2_ZRS"   : "Zone redundant Premium SSD v2 — 3 Availability Zones",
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


def get_private_endpoint_details(storage_account):
    """Extract private endpoint connection details."""
    pe_connections = safe_get(storage_account, "properties", "private_endpoint_connections", default=[])
    
    if not pe_connections or pe_connections == "N/A":
        return "N/A", "N/A", "N/A", "N/A"
    
    pe_names = []
    pe_statuses = []
    pe_provisioning = []
    pe_resource_ids = []
    
    for pe in pe_connections:
        pe_names.append(safe_get(pe, "name", default="unknown"))
        pe_statuses.append(safe_get(pe, "properties", "private_link_service_connection_state", "status", default="unknown"))
        pe_provisioning.append(safe_get(pe, "properties", "provisioning_state", default="unknown"))
        pe_resource_ids.append(safe_get(pe, "properties", "private_endpoint", "id", default="unknown"))
    
    return (
        "; ".join(pe_names),
        "; ".join(pe_statuses),
        "; ".join(pe_provisioning),
        "; ".join(pe_resource_ids)
    )


def get_network_rules(storage_account):
    """Extract network ACL rules."""
    net_acls = safe_get(storage_account, "properties", "network_acls", default={})
    
    default_action = safe_get(net_acls, "default_action", default="N/A")
    bypass = safe_get(net_acls, "bypass", default="N/A")
    
    ip_rules = safe_get(net_acls, "ip_rules", default=[])
    ip_rule_values = [safe_get(rule, "value", default="") for rule in ip_rules if rule]
    
    vnet_rules = safe_get(net_acls, "virtual_network_rules", default=[])
    vnet_ids = [safe_get(rule, "id", default="").split("/")[-1] for rule in vnet_rules if rule]
    
    return default_action, bypass, "; ".join(ip_rule_values), "; ".join(vnet_ids)


def get_encryption_details(storage_account):
    """Extract encryption configuration."""
    encryption = safe_get(storage_account, "properties", "encryption", default={})
    key_source = safe_get(encryption, "key_source", default="N/A")
    
    blob_encryption = safe_get(encryption, "services", "blob", "enabled", default=False)
    file_encryption = safe_get(encryption, "services", "file", "enabled", default=False)
    
    return key_source, blob_encryption, file_encryption


def get_soft_delete_policies(storage_client, rg_name, sa_name):
    """Get blob and container soft delete policies."""
    try:
        blob_service = storage_client.blob_services.get_service_properties(rg_name, sa_name)
        blob_soft_delete_enabled = safe_get(blob_service, "delete_retention_policy", "enabled", default=False)
        blob_soft_delete_days = safe_get(blob_service, "delete_retention_policy", "days", default=0)
        container_soft_delete_enabled = safe_get(blob_service, "container_delete_retention_policy", "enabled", default=False)
        versioning_enabled = safe_get(blob_service, "is_versioning_enabled", default=False)
        restore_policy_enabled = safe_get(blob_service, "restore_policy", "enabled", default=False)
        
        return blob_soft_delete_enabled, blob_soft_delete_days, container_soft_delete_enabled, versioning_enabled, restore_policy_enabled
    except Exception:
        return False, 0, False, False, False


def get_primary_endpoints(storage_account):
    """Extract primary endpoints."""
    endpoints = safe_get(storage_account, "properties", "primary_endpoints", default={})
    
    return {
        "blob": safe_get(endpoints, "blob", default="N/A"),
        "file": safe_get(endpoints, "file", default="N/A"),
        "queue": safe_get(endpoints, "queue", default="N/A"),
        "table": safe_get(endpoints, "table", default="N/A"),
        "dfs": safe_get(endpoints, "dfs", default="N/A"),
        "web": safe_get(endpoints, "web", default="N/A"),
    }


def get_geo_replication_details(storage_account):
    """Extract geo-replication statistics."""
    geo_stats = safe_get(storage_account, "properties", "geo_replication_stats", default={})
    
    status = safe_get(geo_stats, "status", default="N/A")
    last_sync_time = safe_get(geo_stats, "last_sync_time", default="N/A")
    can_failover = safe_get(geo_stats, "can_failover", default=False)
    
    return status, last_sync_time, can_failover


def calculate_provisioned_iops(sku_name, provisioned_capacity_gb, sku_tier):
    """Calculate provisioned IOPS for file shares and premium accounts."""
    if not sku_name or sku_name == "N/A":
        return "N/A"
    
    sku_str = str(sku_name).upper()
    
    # Premium File Share provisioned IOPS
    if "PREMIUM" in sku_str:
        if provisioned_capacity_gb and isinstance(provisioned_capacity_gb, (int, float)):
            # Premium file shares: 100 IOPS per GB provisioned, up to 100,000
            provisioned_iops = provisioned_capacity_gb * 100
            return min(int(provisioned_iops), 100000)
        else:
            return "N/A"
    
    # Standard file shares have baseline IOPS based on size
    if "STANDARD" in sku_str:
        if provisioned_capacity_gb and isinstance(provisioned_capacity_gb, (int, float)):
            if provisioned_capacity_gb <= 100:
                return 1000
            elif provisioned_capacity_gb <= 1024:
                return provisioned_capacity_gb * 10
            else:
                return 10000
        else:
            return 1000
    
    return "N/A"


def calculate_provisioned_bandwidth(sku_name, provisioned_capacity_gb):
    """Calculate provisioned bandwidth for file shares."""
    if not sku_name or sku_name == "N/A":
        return "N/A"
    
    sku_str = str(sku_name).upper()
    
    if "PREMIUM" in sku_str:
        if provisioned_capacity_gb and isinstance(provisioned_capacity_gb, (int, float)):
            # 1 MB/s per GB provisioned for premium file shares, up to 10,000 MB/s
            bandwidth = provisioned_capacity_gb
            return min(int(bandwidth), 10000)
        else:
            return "N/A"
    
    # Standard file shares have lower bandwidth
    if provisioned_capacity_gb and isinstance(provisioned_capacity_gb, (int, float)):
        if provisioned_capacity_gb <= 100:
            return 50
        elif provisioned_capacity_gb <= 1024:
            return 60
        else:
            return 100
    
    return "N/A"


# ══════════════════════════════════════════════════════════════
# MAIN COLLECTION FUNCTION WITH CHECKPOINT SUPPORT
# ══════════════════════════════════════════════════════════════

def collect_storage_report():
    """Main function to collect and generate storage report with checkpoint support."""

    print("\n" + "="*60)
    print("  Azure Storage Performance & Metrics Report")
    print("="*60)
    print(f"  Metrics Window : Last {CONFIG['metrics_lookback_hours']} hours")
    print(f"  Interval       : {CONFIG['metrics_interval']}")
    print(f"  Resume Mode    : {'ENABLED' if CONFIG['resume_mode'] else 'DISABLED'}")
    print(f"  Started At     : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*60 + "\n")

    # Initialize checkpoint manager
    checkpoint = CheckpointManager(CONFIG["checkpoint_file"])
    
    if CONFIG["resume_mode"]:
        checkpoint_loaded = checkpoint.load()
        if checkpoint_loaded:
            progress = checkpoint.get_progress_summary()
            print(f"📊 Resume progress: {progress['completed_subscriptions']} subscriptions, "
                  f"{progress['completed_accounts']} accounts, "
                  f"{progress['total_records']} records already collected\n")
        else:
            print("⚠ No checkpoint found. Starting fresh.\n")
            checkpoint.clear()
    else:
        checkpoint.clear()
        print("Starting fresh (resume mode disabled)\n")

    # ── Authenticate ──────────────────────────────────────────
    print("Authenticating to Azure...")
    try:
        credential = AzureCliCredential()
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

    print(f"✓ Found {len(subscriptions)} total subscription(s)")

    # Filter out already completed subscriptions if in resume mode
    if CONFIG["resume_mode"]:
        pending_subs = [
            s for s in subscriptions 
            if not checkpoint.is_subscription_completed(s.subscription_id)
        ]
        skipped_subs = len(subscriptions) - len(pending_subs)
        if skipped_subs > 0:
            print(f"  ⏭ Skipping {skipped_subs} already completed subscription(s)")
        subscriptions = pending_subs

    print(f"✓ Processing {len(subscriptions)} subscription(s)\n")

    # ── Time window for metrics ───────────────────────────────
    end_time   = datetime.datetime.utcnow()
    start_time = end_time - datetime.timedelta(hours=CONFIG["metrics_lookback_hours"])

    print(f"Metrics time range:")
    print(f"  From : {start_time.strftime('%Y-%m-%d %H:%M:%S')} UTC")
    print(f"  To   : {end_time.strftime('%Y-%m-%d %H:%M:%S')} UTC\n")

    # ── Results collector ─────────────────────────────────────
    if CONFIG["resume_mode"]:
        all_records = checkpoint.get_collected_records()
        print(f"📦 Loaded {len(all_records)} existing records from checkpoint\n")
    else:
        all_records = []
    
    timestamp   = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
    total_accounts_processed = 0
    total_accounts_skipped = 0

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
            checkpoint.mark_subscription_completed(sub_id, sub_name)
            continue

        try:
            storage_accounts = list(storage_client.storage_accounts.list())
        except Exception as e:
            print(f"  ✗ Cannot list storage accounts: {e}\n")
            checkpoint.mark_subscription_completed(sub_id, sub_name)
            continue

        print(f"  Storage Accounts found: {len(storage_accounts)}")
        
        accounts_to_process = []
        if CONFIG["resume_mode"]:
            for sa in storage_accounts:
                if not checkpoint.is_account_completed(sub_id, sa.name):
                    accounts_to_process.append(sa)
                else:
                    total_accounts_skipped += 1
            print(f"  Accounts to process: {len(accounts_to_process)} (skipping {len(storage_accounts) - len(accounts_to_process)} completed)")
        else:
            accounts_to_process = storage_accounts

        subscription_records = []
        
        for sa_idx, sa in enumerate(accounts_to_process, 1):

            sa_name = sa.name
            sa_rg   = sa.id.split("/")[4] if sa.id else "N/A"

            print(f"\n  [{sa_idx}/{len(accounts_to_process)}] {sa_name}")
            print(f"    RG       : {sa_rg}")
            print(f"    Location : {safe_get(sa, 'location', default='N/A')}")

            # ── Basic storage account properties ──────────────
            sku_name        = safe_get(sa, "sku",  "name",  default="N/A")
            sku_tier        = safe_get(sa, "sku",  "tier",  default="N/A")
            kind            = safe_get(sa, "kind",          default="N/A")
            location        = safe_get(sa, "location",      default="N/A")
            access_tier     = safe_get(sa, "access_tier",   default="N/A")
            provisioning_state = safe_get(sa, "properties", "provisioning_state", default="N/A")
            creation_time   = safe_get(sa, "properties", "creation_time", default="N/A")
            tags            = json.dumps(safe_get(sa, "tags", default={})) if safe_get(sa, "tags", default={}) else "N/A"

            secondary_loc   = safe_get(sa, "properties", "secondary_location", default="N/A")

            sku_conversion_status = safe_get(sa, "properties", "storage_account_sku_conversion_status", "status", default="N/A")
            sku_conversion_target = safe_get(sa, "properties", "storage_account_sku_conversion_status", "target_sku_name", default="N/A")
            is_sku_conversion_blocked = safe_get(sa, "properties", "is_sku_conversion_blocked", default=False)

            replication_type = "N/A"
            if sku_name != "N/A":
                parts = str(sku_name).split("_")
                replication_type = parts[-1] if len(parts) > 1 else sku_name

            performance_tier = "N/A"
            if sku_name != "N/A":
                if "Premium" in str(sku_name):
                    performance_tier = "Premium"
                elif "Standard" in str(sku_name):
                    performance_tier = "Standard"

            disk_layout = get_disk_layout(sa)
            ingress_limit, egress_limit = get_throughput_limits(sku_name)

            # ── Security & Access ──────────────────────────────
            public_network_access = safe_get(sa, "properties", "public_network_access", default="Enabled")
            allow_blob_public_access = safe_get(sa, "properties", "allow_blob_public_access", default=True)
            allow_shared_key_access = safe_get(sa, "properties", "allow_shared_key_access", default=True)
            allow_cross_tenant_replication = safe_get(sa, "properties", "allow_cross_tenant_replication", default=True)
            min_tls_version = safe_get(sa, "properties", "minimum_tls_version", default="TLS1_2")
            https_only = safe_get(sa, "properties", "supports_https_traffic_only", default=True)
            default_oauth = safe_get(sa, "properties", "default_to_oauth_authentication", default=False)

            # ── Network Rules ──────────────────────────────────
            default_action, bypass, ip_rules, vnet_rules = get_network_rules(sa)

            # ── Private Endpoints ──────────────────────────────
            pe_names, pe_statuses, pe_provisioning, pe_resource_ids = get_private_endpoint_details(sa)

            # ── Primary Endpoints ──────────────────────────────
            endpoints = get_primary_endpoints(sa)

            # ── Routing ────────────────────────────────────────
            routing_choice = safe_get(sa, "properties", "routing_preference", "routing_choice", default="N/A")
            publish_internet_endpoints = safe_get(sa, "properties", "routing_preference", "publish_internet_endpoints", default=False)
            publish_microsoft_endpoints = safe_get(sa, "properties", "routing_preference", "publish_microsoft_endpoints", default=False)

            # ── Encryption ─────────────────────────────────────
            encryption_key_source, blob_encryption_enabled, file_encryption_enabled = get_encryption_details(sa)

            # ── Key Creation Times ─────────────────────────────
            key1_creation = safe_get(sa, "properties", "key_creation_time", "key1", default="N/A")
            key2_creation = safe_get(sa, "properties", "key_creation_time", "key2", default="N/A")

            # ── Account Status ─────────────────────────────────
            status_primary = safe_get(sa, "properties", "status_of_primary", default="N/A")
            status_secondary = safe_get(sa, "properties", "status_of_secondary", default="N/A")
            migration_in_progress = safe_get(sa, "properties", "account_migration_in_progress", default=False)

            # ── Special Features ───────────────────────────────
            hns_enabled = safe_get(sa, "properties", "is_hns_enabled", default=False)
            immutable_storage_enabled = safe_get(sa, "properties", "immutable_storage_with_versioning", "enabled", default=False)

            # ── Soft Delete & Protection ───────────────────────
            blob_soft_delete_enabled, blob_soft_delete_days, container_soft_delete_enabled, versioning_enabled, restore_policy_enabled = get_soft_delete_policies(storage_client, sa_rg, sa_name)

            # ── Geo-Replication ────────────────────────────────
            geo_status, geo_last_sync, geo_can_failover = get_geo_replication_details(sa)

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
            used_cap_bytes      = metrics.get("UsedCapacity")
            blob_cap_bytes      = metrics.get("Blob_BlobCapacity")
            file_cap_bytes      = metrics.get("File_FileCapacity")
            blob_prov_bytes     = metrics.get("Blob_BlobProvisionedSize")
            index_cap_bytes     = metrics.get("Blob_IndexCapacity")
            table_cap_bytes     = metrics.get("Table_TableCapacity")
            queue_cap_bytes     = metrics.get("Queue_QueueCapacity")

            used_capacity_gb    = bytes_to_gb(used_cap_bytes)
            blob_capacity_gb    = bytes_to_gb(blob_cap_bytes)
            file_capacity_gb    = bytes_to_gb(file_cap_bytes)
            index_capacity_gb   = bytes_to_gb(index_cap_bytes)
            table_capacity_gb   = bytes_to_gb(table_cap_bytes)
            queue_capacity_gb   = bytes_to_gb(queue_cap_bytes)

            allocated_cap_gb    = bytes_to_gb(blob_prov_bytes)
            if allocated_cap_gb == "N/A" and isinstance(used_capacity_gb, float):
                allocated_cap_gb = round2(used_capacity_gb * 1.2)

            util_pct = get_utilization_percent(used_capacity_gb, allocated_cap_gb)

            blob_count          = round2(metrics.get("Blob_BlobCount"))
            container_count     = round2(metrics.get("Blob_ContainerCount"))
            file_share_count    = round2(metrics.get("File_FileShareCount"))
            file_share_quota    = bytes_to_gb(metrics.get("File_FileShareCapacityQuota"))
            file_snapshot_count = round2(metrics.get("File_FileShareSnapshotCount"))
            file_snapshot_size  = bytes_to_gb(metrics.get("File_FileShareSnapshotSize"))
            table_count         = round2(metrics.get("Table_TableCount"))
            table_entity_count  = round2(metrics.get("Table_TableEntityCount"))
            queue_count         = round2(metrics.get("Queue_QueueCount"))
            queue_msg_count     = round2(metrics.get("Queue_QueueMessageCount"))

            transactions        = safe_int(metrics.get("Transactions"))
            
            # Get throttle and error metrics with safe conversion
            throttle_request_raw = metrics.get("Throttle_ClientAccountRequest", 0)
            throttle_bandwidth_raw = metrics.get("Throttle_ClientAccountBandwidth", 0)
            error_server_busy_raw = metrics.get("Error_ServerBusy", 0)
            error_server_timeout_raw = metrics.get("Error_ServerTimeout", 0)
            error_auth_raw = metrics.get("Error_Authentication", 0)
            error_authorization_raw = metrics.get("Error_Authorization", 0)
            error_network_raw = metrics.get("Error_Network", 0)
            error_client_timeout_raw = metrics.get("Error_ClientTimeout", 0)
            
            # Convert to safe numeric values
            throttle_request = safe_numeric(throttle_request_raw)
            throttle_bandwidth = safe_numeric(throttle_bandwidth_raw)
            error_server_busy = safe_numeric(error_server_busy_raw)
            error_server_timeout = safe_numeric(error_server_timeout_raw)
            error_auth = safe_numeric(error_auth_raw)
            error_authorization = safe_numeric(error_authorization_raw)
            error_network = safe_numeric(error_network_raw)
            error_client_timeout = safe_numeric(error_client_timeout_raw)

            total_errors = (throttle_request + throttle_bandwidth + error_server_busy + 
                           error_server_timeout + error_auth + error_authorization + 
                           error_network + error_client_timeout)

            ingress_bytes       = metrics.get("Ingress")
            egress_bytes        = metrics.get("Egress")
            ingress_gb          = bytes_to_gb(ingress_bytes)
            egress_gb           = bytes_to_gb(egress_bytes)
            ingress_mb          = bytes_to_mb(ingress_bytes)
            egress_mb           = bytes_to_mb(egress_bytes)

            e2e_latency_ms      = round2(metrics.get("SuccessE2ELatency"))
            server_latency_ms   = round2(metrics.get("SuccessServerLatency"))
            
            # Calculate latency delta safely
            if isinstance(e2e_latency_ms, (int, float)) and isinstance(server_latency_ms, (int, float)):
                latency_delta_ms = round2(e2e_latency_ms - server_latency_ms)
            else:
                latency_delta_ms = "N/A"

            file_e2e_latency    = round2(metrics.get("File_SuccessE2ELatency"))
            file_server_latency = round2(metrics.get("File_SuccessServerLatency"))
            
            if isinstance(file_e2e_latency, (int, float)) and isinstance(file_server_latency, (int, float)):
                file_latency_delta = round2(file_e2e_latency - file_server_latency)
            else:
                file_latency_delta = "N/A"

            availability_pct    = round2(metrics.get("Availability"))
            file_availability   = round2(metrics.get("File_Availability"))

            replication_lag_sec = safe_numeric(metrics.get("ReplicationLagSeconds", 0))
            pending_bytes_repl  = bytes_to_gb(metrics.get("PendingBytesForReplication", 0))
            pending_ops_repl    = safe_numeric(metrics.get("PendingOperationsForReplication", 0))

            estimated_iops = estimate_iops(sku_name, used_capacity_gb if isinstance(used_capacity_gb, (int, float)) else 0)
            
            # Calculate provisioned IOPS and bandwidth for file shares
            provisioned_file_share_iops = calculate_provisioned_iops(sku_name, file_capacity_gb if isinstance(file_capacity_gb, (int, float)) else 0, sku_tier)
            provisioned_bandwidth = calculate_provisioned_bandwidth(sku_name, file_capacity_gb if isinstance(file_capacity_gb, (int, float)) else 0)

            # ── Build record with all requested metrics ───────────────────────────────────
            record = {
                # Identity & Account Info
                "Timestamp"                  : timestamp,
                "Subscription"               : sub_name,
                "SubscriptionId"             : sub_id,
                "ResourceGroup"              : sa_rg,
                "StorageAccount"             : sa_name,
                "ResourceId"                 : sa.id,
                "Location"                   : location,
                "SecondaryLocation"          : secondary_loc,
                "Kind"                       : kind,
                "AccessTier"                 : access_tier,
                "ProvisioningState"          : provisioning_state,
                "CreationTime"               : creation_time,
                "Tags"                       : tags,

                # SKU & Replication
                "SKU"                        : sku_name,
                "SKUTier"                    : sku_tier,
                "ReplicationType"            : replication_type,
                "PerformanceTier"            : performance_tier,
                "DiskLayout"                 : disk_layout,
                "SKUConversionStatus"        : sku_conversion_status,
                "SKUConversionTarget"        : sku_conversion_target,
                "IsSKUConversionBlocked"     : is_sku_conversion_blocked,
                "IngressLimit"               : ingress_limit,
                "EgressLimit"                : egress_limit,

                # Estimated & Actual IOPS
                "EstimatedIOPS"              : estimated_iops,
                "ProvisionedFileShareIOPS"   : provisioned_file_share_iops,
                "ProvisionedBandwidthMBps"   : provisioned_bandwidth,

                # Storage Capacity
                "UsedCapacityGB"             : used_capacity_gb,
                "AllocatedCapacityGB"        : allocated_cap_gb,
                "UtilizationPercent"         : util_pct,
                "BlobCapacityGB"             : blob_capacity_gb,
                "FileCapacityGB"             : file_capacity_gb,
                "IndexCapacityGB"            : index_capacity_gb,
                "TableCapacityGB"            : table_capacity_gb,
                "QueueCapacityGB"            : queue_capacity_gb,

                # Blob Objects
                "BlobCount"                  : blob_count,
                "ContainerCount"             : container_count,

                # File Shares
                "FileShareCount"             : file_share_count,
                "FileShareCapacityQuotaGB"   : file_share_quota,
                "FileShareSnapshotCount"     : file_snapshot_count,
                "FileShareSnapshotSizeGB"    : file_snapshot_size,

                # Tables & Queues
                "TableCount"                 : table_count,
                "TableEntityCount"           : table_entity_count,
                "QueueCount"                 : queue_count,
                "QueueMessageCount"          : queue_msg_count,

                # Traffic Volume
                "IngressGB"                  : ingress_gb,
                "EgressGB"                   : egress_gb,
                "IngressMB"                  : ingress_mb,
                "EgressMB"                   : egress_mb,

                # Transactions
                "Transactions"               : transactions,
                
                # Throttling & Errors (safe numeric values)
                "Throttle_ClientAccountRequest" : throttle_request,
                "Throttle_ClientAccountBandwidth": throttle_bandwidth,
                "Error_ServerBusy_503"       : error_server_busy,
                "Error_ServerTimeout_500"    : error_server_timeout,
                "Error_Authentication"       : error_auth,
                "Error_Authorization"        : error_authorization,
                "Error_Network"              : error_network,
                "Error_ClientTimeout"        : error_client_timeout,
                "TotalErrors"                : total_errors,

                # E2E Latency
                "SuccessE2ELatencyMs"        : e2e_latency_ms,
                "SuccessServerLatencyMs"     : server_latency_ms,
                "LatencyDeltaMs_Network"     : latency_delta_ms,
                "FileSuccessE2ELatencyMs"    : file_e2e_latency,
                "FileSuccessServerLatencyMs" : file_server_latency,
                "FileLatencyDeltaMs"         : file_latency_delta,

                # Availability Metrics
                "AvailabilityPercent"        : availability_pct,
                "FileAvailabilityPercent"    : file_availability,

                # Geo-Replication
                "GeoReplicationStatus"       : geo_status,
                "GeoReplicationLastSyncTime" : geo_last_sync,
                "GeoReplicationCanFailover"  : geo_can_failover,
                "GeoReplicationLagSeconds"   : replication_lag_sec,

                # Object Replication
                "PendingBytesForReplicationGB": pending_bytes_repl,
                "PendingOperationsForReplication": pending_ops_repl,

                # Account Status
                "StatusOfPrimary"            : status_primary,
                "StatusOfSecondary"          : status_secondary,
                "AccountMigrationInProgress" : migration_in_progress,

                # Public Network Access
                "PublicNetworkAccess"        : public_network_access,
                "NetworkDefaultAction"       : default_action,
                "NetworkBypass"              : bypass,
                "IPFirewallRules"            : ip_rules,
                "VirtualNetworkRules"        : vnet_rules,

                # Private Endpoints
                "PrivateEndpointNames"       : pe_names,
                "PrivateEndpointStatuses"    : pe_statuses,
                "PrivateEndpointProvisioning": pe_provisioning,
                "PrivateEndpointResourceIds" : pe_resource_ids,

                # Primary Endpoints
                "BlobEndpoint"               : endpoints["blob"],
                "FileEndpoint"               : endpoints["file"],
                "QueueEndpoint"              : endpoints["queue"],
                "TableEndpoint"              : endpoints["table"],
                "DFSEndpoint"                : endpoints["dfs"],
                "WebEndpoint"                : endpoints["web"],

                # Routing
                "RoutingChoice"              : routing_choice,
                "PublishInternetEndpoints"   : publish_internet_endpoints,
                "PublishMicrosoftEndpoints"  : publish_microsoft_endpoints,

                # TLS & Access
                "MinimumTLSVersion"          : min_tls_version,
                "HTTPSOnly"                  : https_only,
                "AllowBlobPublicAccess"      : allow_blob_public_access,
                "AllowSharedKeyAccess"       : allow_shared_key_access,
                "AllowCrossTenantReplication": allow_cross_tenant_replication,
                "DefaultOAuthAuthentication" : default_oauth,

                # Encryption
                "EncryptionKeySource"        : encryption_key_source,
                "BlobEncryptionEnabled"      : blob_encryption_enabled,
                "FileEncryptionEnabled"      : file_encryption_enabled,

                # Identity & Auth
                "Key1CreationTime"           : key1_creation,
                "Key2CreationTime"           : key2_creation,

                # Soft Delete & Protection
                "BlobSoftDeleteEnabled"      : blob_soft_delete_enabled,
                "BlobSoftDeleteRetentionDays": blob_soft_delete_days,
                "ContainerSoftDeleteEnabled" : container_soft_delete_enabled,
                "BlobVersioningEnabled"      : versioning_enabled,
                "PointInTimeRestoreEnabled"  : restore_policy_enabled,
                "ImmutabilityPolicyEnabled"  : immutable_storage_enabled,

                # Special Features
                "HNSEnabled_ADLSGen2"        : hns_enabled,
            }

            subscription_records.append(record)
            all_records.append(record)
            total_accounts_processed += 1

            # Save checkpoint after each account
            checkpoint.add_records([record])
            checkpoint.mark_account_completed(sub_id, sa_name)

            # ── Terminal quick view ────────────────────────────
            print(f"    Used Cap   : {used_capacity_gb} GB")
            print(f"    Blobs      : {blob_count}   Containers: {container_count}")
            print(f"    Shares     : {file_share_count}   Tables: {table_count}   Queues: {queue_count}")
            print(f"    Latency    : E2E={e2e_latency_ms}ms  Server={server_latency_ms}ms")
            print(f"    Avail      : {availability_pct}%")
            print(f"    Trans      : {transactions}   Est IOPS: {estimated_iops}")
            print(f"    Throttle   : Request={throttle_request}  Bandwidth={throttle_bandwidth}")
            print(f"    Checkpoint : Saved (total records: {len(all_records)})")

        checkpoint.mark_subscription_completed(sub_id, sub_name)
        print(f"\n  ✓ Completed subscription: {sub_name} ({len(subscription_records)} accounts processed)\n")

    # ══════════════════════════════════════════════════════════
    # FINALIZE AND EXPORT RESULTS
    # ══════════════════════════════════════════════════════════
    if not all_records:
        print("No data collected. Check permissions and subscriptions.")
        if CONFIG["resume_mode"]:
            print("No records found even after resume. Clearing checkpoint.")
            checkpoint.clear()
        return

    print("="*60)
    print("Finalizing report...")
    print("="*60)
    print(f"📊 Summary:")
    print(f"   Total subscriptions processed: {len(subscriptions)}")
    print(f"   Total accounts processed: {total_accounts_processed}")
    print(f"   Total accounts skipped (from previous run): {total_accounts_skipped}")
    print(f"   Total records collected: {len(all_records)}")
    print("")

    print("Exporting results...")
    print("="*60)

    df = pd.DataFrame(all_records)

    df.to_csv(CONFIG["output_csv"], index=False, encoding="utf-8-sig")
    print(f"✓ CSV     : {CONFIG['output_csv']}")

    export_excel(df, CONFIG["output_excel"])
    print(f"✓ Excel   : {CONFIG['output_excel']}")

    export_summary(df, CONFIG["output_summary"], CONFIG["metrics_lookback_hours"])
    print(f"✓ Summary : {CONFIG['output_summary']}")

    print_terminal_summary(df)

    checkpoint.clear()
    print("\n✓ Checkpoint cleared - report completed successfully")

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

        wb = Workbook()

        ws_main = wb.active
        ws_main.title = "Storage Report"

        hdr_fill = PatternFill("solid", fgColor="1F4E79")
        hdr_font = Font(name="Calibri", bold=True, color="FFFFFF", size=11)
        hdr_align= Alignment(horizontal="center", vertical="center", wrap_text=True)
        thin     = Side(style="thin", color="CCCCCC")
        border   = Border(left=thin, right=thin, top=thin, bottom=thin)

        fill_even = PatternFill("solid", fgColor="EBF3FF")
        fill_odd  = PatternFill("solid", fgColor="FFFFFF")

        for r_idx, row in enumerate(dataframe_to_rows(df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_main.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border

                if r_idx == 1:
                    cell.font = hdr_font
                    cell.fill = hdr_fill
                    cell.alignment = hdr_align
                else:
                    cell.font = Font(name="Calibri", size=10)
                    cell.fill = fill_even if r_idx % 2 == 0 else fill_odd
                    cell.alignment = Alignment(horizontal="center", vertical="center")

        for col in ws_main.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                try:
                    max_len = max(max_len, len(str(cell.value or "")))
                except Exception:
                    pass
            ws_main.column_dimensions[col_letter].width = min(max_len + 4, 40)

        ws_main.freeze_panes = "A2"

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
                    cell.font = hdr_font
                    cell.fill = hdr_fill
                    cell.alignment = hdr_align

        ws_cap.freeze_panes = "A2"

        ws_perf = wb.create_sheet("Performance")
        perf_cols = ["Subscription","StorageAccount","Location",
                     "Transactions","EstimatedIOPS","ProvisionedFileShareIOPS","ProvisionedBandwidthMBps",
                     "SuccessE2ELatencyMs","SuccessServerLatencyMs",
                     "AvailabilityPercent","IngressGB","EgressGB","DiskLayout"]

        perf_df = df[[c for c in perf_cols if c in df.columns]].copy()

        for r_idx, row in enumerate(dataframe_to_rows(perf_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_perf.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font
                    cell.fill = hdr_fill
                    cell.alignment = hdr_align

        ws_perf.freeze_panes = "A2"

        ws_err = wb.create_sheet("Errors & Throttling")
        err_cols = ["Subscription","StorageAccount",
                    "Throttle_ClientAccountRequest","Throttle_ClientAccountBandwidth",
                    "Error_ServerBusy_503","Error_ServerTimeout_500",
                    "Error_Authentication","Error_Authorization",
                    "TotalErrors"]

        err_df = df[[c for c in err_cols if c in df.columns]].copy()

        for r_idx, row in enumerate(dataframe_to_rows(err_df, index=False, header=True), 1):
            for c_idx, value in enumerate(row, 1):
                cell = ws_err.cell(row=r_idx, column=c_idx, value=value)
                cell.border = border
                if r_idx == 1:
                    cell.font = hdr_font
                    cell.fill = hdr_fill
                    cell.alignment = hdr_align

        ws_err.freeze_panes = "A2"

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
        "SuccessServerLatencyMs","AvailabilityPercent","IngressGB","EgressGB",
        "Throttle_ClientAccountRequest","Error_ServerBusy_503"
    ]
    for col in numeric_cols:
        if col in df.columns:
            df[col] = pd.to_numeric(df[col], errors="coerce")

    total_accounts    = len(df)
    total_capacity_gb = df["UsedCapacityGB"].sum() if "UsedCapacityGB" in df.columns else 0
    avg_availability  = df["AvailabilityPercent"].mean() if "AvailabilityPercent" in df.columns else 0
    avg_e2e_latency   = df["SuccessE2ELatencyMs"].mean() if "SuccessE2ELatencyMs" in df.columns else 0
    total_trans       = df["Transactions"].sum() if "Transactions" in df.columns else 0
    total_throttle    = df["Throttle_ClientAccountRequest"].sum() if "Throttle_ClientAccountRequest" in df.columns else 0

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
        f"  Total Throttled Requests: {int(total_throttle):,}",
        "",
        "-" * 70,
        "  ACCOUNTS WITH THROTTLING (>0)",
        "-" * 70,
    ]

    if "Throttle_ClientAccountRequest" in df.columns:
        throttled = df[df["Throttle_ClientAccountRequest"] > 0].sort_values(
            "Throttle_ClientAccountRequest", ascending=False
        )
        if len(throttled) > 0:
            for _, r in throttled.head(10).iterrows():
                summary_lines.append(
                    f"  {str(r['StorageAccount']).ljust(35)} "
                    f"Throttled: {int(r['Throttle_ClientAccountRequest']):,} requests"
                )
        else:
            summary_lines.append("  None — no accounts experienced throttling")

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
                    f"E2E: {r['SuccessE2ELatencyMs']}ms"
                )
        else:
            summary_lines.append("  None — all accounts within normal latency range")

    summary_lines += [
        "",
        "-" * 70,
        "  ENCRYPTION & SECURITY SUMMARY",
        "-" * 70,
    ]

    if "HNSEnabled_ADLSGen2" in df.columns:
        hns_count = df[df["HNSEnabled_ADLSGen2"] == True].shape[0]
        summary_lines.append(f"  ADLS Gen2 (HNS) Enabled: {hns_count} accounts")

    if "BlobSoftDeleteEnabled" in df.columns:
        softdel_count = df[df["BlobSoftDeleteEnabled"] == True].shape[0]
        summary_lines.append(f"  Blob Soft Delete Enabled: {softdel_count} accounts")

    if "ImmutabilityPolicyEnabled" in df.columns:
        immut_count = df[df["ImmutabilityPolicyEnabled"] == True].shape[0]
        summary_lines.append(f"  Immutability Policy Enabled: {immut_count} accounts")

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
        "EstimatedIOPS", "ProvisionedFileShareIOPS"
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
    
    if "Throttle_ClientAccountRequest" in df.columns:
        total_throttle = df["Throttle_ClientAccountRequest"].sum()
        print(f"  Total throttled requests: {int(total_throttle):,}")
    
    print("="*60 + "\n")


# ══════════════════════════════════════════════════════════════
# ENTRY POINT
# ══════════════════════════════════════════════════════════════

if __name__ == "__main__":

    import argparse
    parser = argparse.ArgumentParser(
        description="Azure Storage Performance & Metrics Report with Checkpoint/Resume Support"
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
    parser.add_argument(
        "--resume", action="store_true",
        help="Resume from last checkpoint (skip already processed subscriptions and accounts)"
    )
    parser.add_argument(
        "--clear-checkpoint", action="store_true",
        help="Clear existing checkpoint and start fresh"
    )
    args = parser.parse_args()

    checkpoint_file = "storage_report_checkpoint.pkl"
    if args.clear_checkpoint:
        if os.path.exists(checkpoint_file):
            os.remove(checkpoint_file)
            print("✓ Checkpoint cleared")
        else:
            print("No checkpoint file found")
        if not args.resume and len(sys.argv) == 2:
            sys.exit(0)

    CONFIG["metrics_lookback_hours"] = args.hours
    CONFIG["target_subscriptions"]   = args.subs
    CONFIG["metrics_interval"]       = args.interval
    CONFIG["resume_mode"]            = args.resume
    CONFIG["checkpoint_file"]        = checkpoint_file

    collect_storage_report()