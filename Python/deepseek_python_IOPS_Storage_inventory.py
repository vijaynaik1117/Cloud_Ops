#!/usr/bin/env python3
# ============================================================
# azure_storage_comprehensive_performance_report.py
# Enhanced version with complete IOPS metrics, actual IOPS monitoring,
# detailed SKU analysis, and comprehensive storage metrics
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
# ENHANCED CONFIGURATION
# ══════════════════════════════════════════════════════════════
CONFIG = {
    "metrics_lookback_hours" : 24,
    "metrics_interval"       : "PT1H",   # PT1H=1hr, PT5M=5min, PT15M=15min
    "output_csv"     : f"storage_comprehensive_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
    "output_excel"   : f"storage_comprehensive_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx",
    "output_summary" : f"storage_comprehensive_report_{datetime.datetime.now().strftime('%Y%m%d_%H%M%S')}_summary.txt",
    "checkpoint_file": "storage_comprehensive_checkpoint.pkl",
    "target_subscriptions"   : [],
    "resume_mode"            : False,
}

# ══════════════════════════════════════════════════════════════
# ENHANCED IOPS AND SKU CONFIGURATION
# ══════════════════════════════════════════════════════════════

class StorageSKUAnalyzer:
    """Comprehensive SKU analysis with detailed IOPS and throughput capabilities."""
    
    # Complete SKU database with all possible performance characteristics
    SKU_DATABASE = {
        # Premium SSD v2 (Latest generation)
        "PremiumV2_LRS": {
            "tier": "Premium",
            "replication": "LRS",
            "max_iops": 80000,
            "base_iops": 3000,
            "iops_per_tb": 500,
            "max_throughput_mbps": 1250,
            "base_throughput_mbps": 40,
            "throughput_per_tb_mbps": 60,
            "min_capacity_gb": 1,
            "max_capacity_gb": 1048576,
            "description": "Premium SSD v2 - Highest performance with sub-millisecond latency",
            "use_case": "Mission-critical, high-transaction workloads, SAP HANA",
        },
        "PremiumV2_ZRS": {
            "tier": "Premium",
            "replication": "ZRS",
            "max_iops": 80000,
            "base_iops": 3000,
            "iops_per_tb": 500,
            "max_throughput_mbps": 1250,
            "base_throughput_mbps": 40,
            "throughput_per_tb_mbps": 60,
            "min_capacity_gb": 1,
            "max_capacity_gb": 1048576,
            "description": "Premium SSD v2 Zone Redundant - Zone-level resilience",
            "use_case": "Mission-critical workloads requiring zone redundancy",
        },
        
        # Premium SSD
        "Premium_LRS": {
            "tier": "Premium",
            "replication": "LRS",
            "max_iops": 100000,
            "base_iops": 120,
            "iops_per_gb": 0.5,
            "max_throughput_mbps": 2000,
            "base_throughput_mbps": 25,
            "throughput_per_gb_mbps": 0.1,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Premium SSD - High-performance SSD storage",
            "use_case": "Production workloads, VMs, databases",
        },
        "Premium_ZRS": {
            "tier": "Premium",
            "replication": "ZRS",
            "max_iops": 100000,
            "base_iops": 120,
            "iops_per_gb": 0.5,
            "max_throughput_mbps": 2000,
            "base_throughput_mbps": 25,
            "throughput_per_gb_mbps": 0.1,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Premium SSD Zone Redundant - Zone-level resilience",
            "use_case": "Production workloads requiring zone redundancy",
        },
        
        # Standard HDD/SSD
        "Standard_LRS": {
            "tier": "Standard",
            "replication": "LRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD/HDD - Cost-effective storage",
            "use_case": "General purpose, dev/test, backup storage",
        },
        "Standard_ZRS": {
            "tier": "Standard",
            "replication": "ZRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD Zone Redundant",
            "use_case": "General purpose with zone redundancy",
        },
        "Standard_GRS": {
            "tier": "Standard",
            "replication": "GRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD with Geo-redundancy",
            "use_case": "Disaster recovery requirements",
        },
        "Standard_RAGRS": {
            "tier": "Standard",
            "replication": "RA-GRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD with Read-Access Geo-redundancy",
            "use_case": "Read-access disaster recovery",
        },
        "Standard_GZRS": {
            "tier": "Standard",
            "replication": "GZRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD with Geo-Zone Redundancy",
            "use_case": "Maximum data protection with zone redundancy",
        },
        "Standard_RAGZRS": {
            "tier": "Standard",
            "replication": "RA-GZRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.04,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 60,
            "throughput_per_gb_mbps": 0.05,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard SSD with Read-Access Geo-Zone Redundancy",
            "use_case": "Maximum read availability with zone and geo redundancy",
        },
        
        # Archive and Cool tiers
        "StandardV2_LRS": {
            "tier": "Standard",
            "replication": "LRS",
            "max_iops": 20000,
            "base_iops": 500,
            "iops_per_gb": 0.03,
            "max_throughput_mbps": 1000,
            "base_throughput_mbps": 50,
            "throughput_per_gb_mbps": 0.04,
            "min_capacity_gb": 1,
            "max_capacity_gb": 32767,
            "description": "Standard V2 - Optimized for large datasets",
            "use_case": "Big data, analytics, backup archives",
        },
    }
    
    @classmethod
    def get_sku_details(cls, sku_name):
        """Get comprehensive SKU details."""
        if not sku_name or sku_name == "N/A":
            return None
        
        # Normalize SKU name
        sku_normalized = str(sku_name).upper()
        
        # Find exact match or partial match
        for key, details in cls.SKU_DATABASE.items():
            if key.upper() in sku_normalized or sku_normalized in key.upper():
                return details
        
        # Return default based on tier detection
        if "PREMIUM" in sku_normalized:
            return cls.SKU_DATABASE.get("Premium_LRS")
        elif "STANDARD" in sku_normalized:
            return cls.SKU_DATABASE.get("Standard_LRS")
        
        return None
    
    @classmethod
    def calculate_estimated_iops(cls, sku_name, capacity_gb):
        """Calculate estimated IOPS based on SKU and capacity."""
        if not isinstance(capacity_gb, (int, float)) or capacity_gb <= 0:
            return "N/A"
        
        sku_details = cls.get_sku_details(sku_name)
        if not sku_details:
            return "N/A"
        
        if "PremiumV2" in str(sku_name):
            # Premium V2 formula: 3000 + (capacity_gb - 1) * 500, capped at 80000
            base_iops = sku_details.get("base_iops", 3000)
            iops_per_tb = sku_details.get("iops_per_tb", 500)
            capacity_tb = capacity_gb / 1024
            estimated = base_iops + (capacity_tb * iops_per_tb) if capacity_tb > 1 else base_iops
            return min(int(estimated), sku_details.get("max_iops", 80000))
        
        elif "Premium" in str(sku_name):
            # Premium formula: 120 + capacity_gb * 0.5, capped at 100000
            iops_per_gb = sku_details.get("iops_per_gb", 0.5)
            estimated = sku_details.get("base_iops", 120) + (capacity_gb * iops_per_gb)
            return min(int(estimated), sku_details.get("max_iops", 100000))
        
        else:
            # Standard formula: 500 + capacity_gb * 0.04, capped at 20000
            iops_per_gb = sku_details.get("iops_per_gb", 0.04)
            estimated = sku_details.get("base_iops", 500) + (capacity_gb * iops_per_gb)
            return min(int(estimated), sku_details.get("max_iops", 20000))
    
    @classmethod
    def calculate_estimated_throughput(cls, sku_name, capacity_gb):
        """Calculate estimated throughput in MBps."""
        if not isinstance(capacity_gb, (int, float)) or capacity_gb <= 0:
            return "N/A"
        
        sku_details = cls.get_sku_details(sku_name)
        if not sku_details:
            return "N/A"
        
        if "PremiumV2" in str(sku_name):
            base_tp = sku_details.get("base_throughput_mbps", 40)
            tp_per_tb = sku_details.get("throughput_per_tb_mbps", 60)
            capacity_tb = capacity_gb / 1024
            estimated = base_tp + (capacity_tb * tp_per_tb)
            return min(int(estimated), sku_details.get("max_throughput_mbps", 1250))
        
        elif "Premium" in str(sku_name):
            base_tp = sku_details.get("base_throughput_mbps", 25)
            tp_per_gb = sku_details.get("throughput_per_gb_mbps", 0.1)
            estimated = base_tp + (capacity_gb * tp_per_gb)
            return min(int(estimated), sku_details.get("max_throughput_mbps", 2000))
        
        else:
            base_tp = sku_details.get("base_throughput_mbps", 60)
            tp_per_gb = sku_details.get("throughput_per_gb_mbps", 0.05)
            estimated = base_tp + (capacity_gb * tp_per_gb)
            return min(int(estimated), sku_details.get("max_throughput_mbps", 1000))


# ══════════════════════════════════════════════════════════════
# ENHANCED METRICS COLLECTION
# ══════════════════════════════════════════════════════════════

class EnhancedMetricsCollector:
    """Collect all possible storage metrics including IOPS and performance data."""
    
    # Comprehensive list of all available storage metrics
    ALL_METRICS = {
        # Account-level metrics (Microsoft.Storage/storageAccounts)
        "account": [
            "UsedCapacity", "Transactions", "Ingress", "Egress",
            "SuccessE2ELatency", "SuccessServerLatency", "Availability",
            "ReplicationLagSeconds", "PendingBytesForReplication",
            "PendingOperationsForReplication", "Capacity", "TenantCapacity",
            "TenantUsedCapacity", "TotalIngress", "TotalEgress"
        ],
        
        # Blob metrics
        "blob": [
            "BlobCapacity", "BlobCount", "ContainerCount",
            "BlobProvisionedSize", "IndexCapacity", "Transactions",
            "Ingress", "Egress", "SuccessE2ELatency", "SuccessServerLatency",
            "Availability", "ListCount", "ListObjectsCount",
            "ListAccountCount", "ListContainersCount", "ListBlobsCount",
            "PutBlobCount", "PutBlockCount", "PutBlockListCount",
            "GetBlobCount", "GetBlobPropertiesCount", "GetBlobMetadataCount",
            "DeleteBlobCount", "SetBlobPropertiesCount", "SetBlobMetadataCount",
            "SetBlobTierCount", "CopyBlobCount", "SnapshotBlobCount",
            "LeaseBlobCount", "LeaseContainerCount", "AppendBlobCount"
        ],
        
        # File metrics
        "file": [
            "FileCapacity", "FileCount", "FileShareCount",
            "FileShareCapacityQuota", "FileShareSnapshotCount",
            "FileShareSnapshotSize", "Transactions", "Ingress", "Egress",
            "SuccessE2ELatency", "SuccessServerLatency", "Availability",
            "DeleteShareCount", "DeleteFileCount", "CreateShareCount",
            "CreateFileCount", "ListSharesCount", "ListFilesCount",
            "GetSharePropertiesCount", "GetFilePropertiesCount",
            "SetSharePropertiesCount", "SetFilePropertiesCount"
        ],
        
        # Table metrics
        "table": [
            "TableCapacity", "TableCount", "TableEntityCount",
            "Transactions", "Ingress", "Egress", "SuccessE2ELatency",
            "SuccessServerLatency", "Availability"
        ],
        
        # Queue metrics
        "queue": [
            "QueueCapacity", "QueueCount", "QueueMessageCount",
            "Transactions", "Ingress", "Egress", "SuccessE2ELatency",
            "SuccessServerLatency", "Availability"
        ],
        
        # Advanced performance metrics
        "performance": [
            "ReadOperations", "WriteOperations", "ListOperations",
            "OtherOperations", "ReadBytes", "WriteBytes",
            "ThrottlingError", "ClientOtherError", "ClientTimeoutError",
            "ServerOtherError", "ServerTimeoutError", "AuthorizationError",
            "NetworkError", "AuthenticationError"
        ]
    }
    
    @staticmethod
    def get_metric_value(monitor_client, resource_id, metric_name, 
                        start_time, end_time, interval,
                        aggregation="Average", namespace=None, filter_str=None):
        """Query a single metric with enhanced error handling."""
        try:
            kwargs = {
                "resource_uri": resource_id,
                "timespan": f"{start_time.isoformat()}/{end_time.isoformat()}",
                "interval": interval,
                "metricnames": metric_name,
                "aggregation": aggregation,
            }
            if namespace:
                kwargs["metricnamespace"] = namespace
            if filter_str:
                kwargs["filter"] = filter_str
            
            response = monitor_client.metrics.list(**kwargs)
            
            values = []
            timestamps = []
            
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
                            timestamps.append(dp.time_stamp)
            
            if values:
                result = {
                    "average": sum(values) / len(values),
                    "total": sum(values),
                    "maximum": max(values),
                    "minimum": min(values),
                    "count": len(values),
                    "latest": values[-1] if values else None,
                    "timestamps": timestamps,
                    "values": values
                }
                return result
            
            return None
            
        except Exception as e:
            return None
    
    @classmethod
    def get_actual_iops(cls, monitor_client, resource_id, start_time, end_time, interval):
        """Calculate actual IOPS from transaction metrics."""
        # Get total operations per second
        transactions = cls.get_metric_value(
            monitor_client, resource_id, "Transactions",
            start_time, end_time, interval, "Total"
        )
        
        if not transactions:
            return None
        
        # Calculate average IOPS (total transactions / seconds in window)
        window_seconds = (end_time - start_time).total_seconds()
        avg_iops = transactions.get("total", 0) / window_seconds if window_seconds > 0 else 0
        
        # Get read/write operations separately
        read_ops = cls.get_metric_value(
            monitor_client, resource_id, "ReadOperations",
            start_time, end_time, interval, "Total"
        )
        
        write_ops = cls.get_metric_value(
            monitor_client, resource_id, "WriteOperations",
            start_time, end_time, interval, "Total"
        )
        
        read_iops = read_ops.get("total", 0) / window_seconds if read_ops and window_seconds > 0 else 0
        write_iops = write_ops.get("total", 0) / window_seconds if write_ops and window_seconds > 0 else 0
        
        # Get peak IOPS (maximum in any interval)
        peak_iops = 0
        if transactions and transactions.get("values"):
            # Convert from per-interval to per-second
            interval_seconds = cls._parse_interval_to_seconds(interval)
            if interval_seconds > 0:
                peak_iops = max(transactions["values"]) / interval_seconds
        
        return {
            "average_iops": round(avg_iops, 2),
            "average_read_iops": round(read_iops, 2),
            "average_write_iops": round(write_iops, 2),
            "peak_iops": round(peak_iops, 2),
            "total_transactions": int(transactions.get("total", 0)),
            "max_transactions_per_interval": int(transactions.get("maximum", 0)),
            "min_transactions_per_interval": int(transactions.get("minimum", 0))
        }
    
    @classmethod
    def get_actual_throughput(cls, monitor_client, resource_id, start_time, end_time, interval):
        """Calculate actual throughput in MBps."""
        ingress = cls.get_metric_value(
            monitor_client, resource_id, "Ingress",
            start_time, end_time, interval, "Total"
        )
        
        egress = cls.get_metric_value(
            monitor_client, resource_id, "Egress",
            start_time, end_time, interval, "Total"
        )
        
        if not ingress and not egress:
            return None
        
        window_seconds = (end_time - start_time).total_seconds()
        
        # Convert bytes to MB and calculate per second
        avg_ingress_mbps = (ingress.get("total", 0) / (1024 * 1024)) / window_seconds if ingress and window_seconds > 0 else 0
        avg_egress_mbps = (egress.get("total", 0) / (1024 * 1024)) / window_seconds if egress and window_seconds > 0 else 0
        
        # Peak throughput
        interval_seconds = cls._parse_interval_to_seconds(interval)
        peak_ingress_mbps = 0
        peak_egress_mbps = 0
        
        if ingress and ingress.get("values") and interval_seconds > 0:
            peak_bytes_per_interval = max(ingress["values"])
            peak_ingress_mbps = (peak_bytes_per_interval / (1024 * 1024)) / interval_seconds
        
        if egress and egress.get("values") and interval_seconds > 0:
            peak_bytes_per_interval = max(egress["values"])
            peak_egress_mbps = (peak_bytes_per_interval / (1024 * 1024)) / interval_seconds
        
        return {
            "average_ingress_mbps": round(avg_ingress_mbps, 2),
            "average_egress_mbps": round(avg_egress_mbps, 2),
            "peak_ingress_mbps": round(peak_ingress_mbps, 2),
            "peak_egress_mbps": round(peak_egress_mbps, 2),
            "total_ingress_gb": ingress.get("total", 0) / (1024**3) if ingress else 0,
            "total_egress_gb": egress.get("total", 0) / (1024**3) if egress else 0
        }
    
    @classmethod
    def get_latency_metrics(cls, monitor_client, resource_id, start_time, end_time, interval):
        """Get comprehensive latency metrics."""
        e2e_latency = cls.get_metric_value(
            monitor_client, resource_id, "SuccessE2ELatency",
            start_time, end_time, interval, "Average"
        )
        
        server_latency = cls.get_metric_value(
            monitor_client, resource_id, "SuccessServerLatency",
            start_time, end_time, interval, "Average"
        )
        
        result = {
            "avg_e2e_latency_ms": round(e2e_latency.get("average", 0), 2) if e2e_latency else "N/A",
            "max_e2e_latency_ms": round(e2e_latency.get("maximum", 0), 2) if e2e_latency else "N/A",
            "min_e2e_latency_ms": round(e2e_latency.get("minimum", 0), 2) if e2e_latency else "N/A",
            "avg_server_latency_ms": round(server_latency.get("average", 0), 2) if server_latency else "N/A",
            "max_server_latency_ms": round(server_latency.get("maximum", 0), 2) if server_latency else "N/A",
            "network_latency_ms": "N/A"
        }
        
        # Calculate network latency (E2E - Server)
        if isinstance(result["avg_e2e_latency_ms"], (int, float)) and isinstance(result["avg_server_latency_ms"], (int, float)):
            result["network_latency_ms"] = round(result["avg_e2e_latency_ms"] - result["avg_server_latency_ms"], 2)
        
        return result
    
    @staticmethod
    def _parse_interval_to_seconds(interval):
        """Convert ISO 8601 duration to seconds."""
        if interval == "PT1H":
            return 3600
        elif interval == "PT5M":
            return 300
        elif interval == "PT15M":
            return 900
        elif interval == "PT30M":
            return 1800
        elif interval == "P1D":
            return 86400
        else:
            return 3600  # Default to 1 hour


# ══════════════════════════════════════════════════════════════
# CHECKPOINT MANAGEMENT (Same as before but enhanced)
# ══════════════════════════════════════════════════════════════

class CheckpointManager:
    """Manages checkpoint saving and loading for resume capability."""
    
    def __init__(self, checkpoint_file):
        self.checkpoint_file = checkpoint_file
        self.checkpoint_data = {
            "completed_subscriptions": [],
            "completed_accounts": {},
            "last_updated": None,
            "total_records_collected": 0,
            "all_records": []
        }
    
    def load(self):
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
        try:
            self.checkpoint_data["last_updated"] = datetime.datetime.now().isoformat()
            with open(self.checkpoint_file, 'wb') as f:
                pickle.dump(self.checkpoint_data, f)
            return True
        except Exception as e:
            print(f"⚠ Failed to save checkpoint: {e}")
            return False
    
    def mark_subscription_completed(self, subscription_id, subscription_name):
        if subscription_id not in self.checkpoint_data["completed_subscriptions"]:
            self.checkpoint_data["completed_subscriptions"].append(subscription_id)
        self.save()
    
    def is_subscription_completed(self, subscription_id):
        return subscription_id in self.checkpoint_data["completed_subscriptions"]
    
    def mark_account_completed(self, subscription_id, account_name):
        if subscription_id not in self.checkpoint_data["completed_accounts"]:
            self.checkpoint_data["completed_accounts"][subscription_id] = []
        if account_name not in self.checkpoint_data["completed_accounts"][subscription_id]:
            self.checkpoint_data["completed_accounts"][subscription_id].append(account_name)
        self.save()
    
    def is_account_completed(self, subscription_id, account_name):
        if subscription_id in self.checkpoint_data["completed_accounts"]:
            return account_name in self.checkpoint_data["completed_accounts"][subscription_id]
        return False
    
    def add_records(self, records):
        self.checkpoint_data["all_records"].extend(records)
        self.checkpoint_data["total_records_collected"] = len(self.checkpoint_data["all_records"])
        self.save()
    
    def get_collected_records(self):
        return self.checkpoint_data["all_records"]
    
    def clear(self):
        if os.path.exists(self.checkpoint_file):
            try:
                os.remove(self.checkpoint_file)
                print("✓ Checkpoint file cleared")
            except Exception as e:
                print(f"⚠ Failed to clear checkpoint: {e}")
    
    def get_progress_summary(self):
        completed_subs = len(self.checkpoint_data["completed_subscriptions"])
        total_accounts_completed = sum(len(accounts) for accounts in self.checkpoint_data["completed_accounts"].values())
        return {
            "completed_subscriptions": completed_subs,
            "completed_accounts": total_accounts_completed,
            "total_records": self.checkpoint_data["total_records_collected"]
        }


# ══════════════════════════════════════════════════════════════
# HELPER FUNCTIONS (Simplified from original)
# ══════════════════════════════════════════════════════════════

def safe_get(obj, *keys, default="N/A"):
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
    if value_bytes is None or value_bytes == "N/A":
        return "N/A"
    try:
        return round(float(value_bytes) / (1024 ** 3), 2)
    except Exception:
        return "N/A"

def round2(value):
    if value is None or value == "N/A":
        return "N/A"
    try:
        return round(float(value), 2)
    except Exception:
        return "N/A"

def safe_numeric(value):
    if value is None or value == "N/A":
        return 0
    try:
        return float(value)
    except (ValueError, TypeError):
        return 0


# ══════════════════════════════════════════════════════════════
# MAIN COLLECTION FUNCTION
# ══════════════════════════════════════════════════════════════

def collect_storage_report():
    """Main function with enhanced IOPS and performance metrics."""
    
    print("\n" + "="*70)
    print("  AZURE STORAGE COMPREHENSIVE PERFORMANCE REPORT")
    print("  With Complete IOPS Metrics, Actual Performance, and SKU Analysis")
    print("="*70)
    print(f"  Metrics Window : Last {CONFIG['metrics_lookback_hours']} hours")
    print(f"  Interval       : {CONFIG['metrics_interval']}")
    print(f"  Resume Mode    : {'ENABLED' if CONFIG['resume_mode'] else 'DISABLED'}")
    print(f"  Started At     : {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')}")
    print("="*70 + "\n")
    
    # Initialize checkpoint
    checkpoint = CheckpointManager(CONFIG["checkpoint_file"])
    if CONFIG["resume_mode"]:
        checkpoint.load()
    else:
        checkpoint.clear()
    
    # Authenticate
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
    
    # Get subscriptions
    print("Fetching subscriptions...")
    all_subs = list(sub_client.subscriptions.list())
    if CONFIG["target_subscriptions"]:
        subscriptions = [s for s in all_subs if s.subscription_id in CONFIG["target_subscriptions"]]
    else:
        subscriptions = all_subs
    
    print(f"✓ Found {len(subscriptions)} total subscription(s)")
    
    if CONFIG["resume_mode"]:
        pending_subs = [s for s in subscriptions if not checkpoint.is_subscription_completed(s.subscription_id)]
        skipped_subs = len(subscriptions) - len(pending_subs)
        if skipped_subs > 0:
            print(f"  ⏭ Skipping {skipped_subs} already completed subscription(s)")
        subscriptions = pending_subs
    
    print(f"✓ Processing {len(subscriptions)} subscription(s)\n")
    
    # Time window
    end_time = datetime.datetime.utcnow()
    start_time = end_time - datetime.timedelta(hours=CONFIG["metrics_lookback_hours"])
    print(f"Metrics time range: {start_time.strftime('%Y-%m-%d %H:%M:%S')} to {end_time.strftime('%Y-%m-%d %H:%M:%S')} UTC\n")
    
    # Results collector
    if CONFIG["resume_mode"]:
        all_records = checkpoint.get_collected_records()
        print(f"📦 Loaded {len(all_records)} existing records from checkpoint\n")
    else:
        all_records = []
    
    timestamp = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    total_accounts_processed = 0
    total_accounts_skipped = 0
    
    # Process subscriptions
    for sub_idx, sub in enumerate(subscriptions, 1):
        sub_id = sub.subscription_id
        sub_name = sub.display_name
        
        print(f"[{sub_idx}/{len(subscriptions)}] Subscription: {sub_name} ({sub_id})")
        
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
            sa_rg = sa.id.split("/")[4] if sa.id else "N/A"
            
            print(f"\n  [{sa_idx}/{len(accounts_to_process)}] {sa_name} (RG: {sa_rg})")
            
            # Get basic properties
            sku_name = safe_get(sa, "sku", "name", default="N/A")
            location = safe_get(sa, "location", default="N/A")
            kind = safe_get(sa, "kind", default="N/A")
            
            print(f"    SKU: {sku_name}, Location: {location}")
            
            # Get capacity
            used_cap_bytes = None
            try:
                metrics_collector = EnhancedMetricsCollector()
                used_cap_metric = metrics_collector.get_metric_value(
                    monitor_client, sa.id, "UsedCapacity",
                    start_time, end_time, CONFIG["metrics_interval"], "Average"
                )
                if used_cap_metric:
                    used_cap_bytes = used_cap_metric.get("average", 0)
            except Exception:
                pass
            
            used_capacity_gb = bytes_to_gb(used_cap_bytes) if used_cap_bytes else "N/A"
            
            # Calculate estimated IOPS and throughput
            estimated_iops = StorageSKUAnalyzer.calculate_estimated_iops(sku_name, used_capacity_gb if isinstance(used_capacity_gb, (int, float)) else 0)
            estimated_throughput = StorageSKUAnalyzer.calculate_estimated_throughput(sku_name, used_capacity_gb if isinstance(used_capacity_gb, (int, float)) else 0)
            sku_details = StorageSKUAnalyzer.get_sku_details(sku_name)
            
            # Get actual IOPS
            print(f"    Collecting actual IOPS metrics...")
            actual_iops = metrics_collector.get_actual_iops(
                monitor_client, sa.id, start_time, end_time, CONFIG["metrics_interval"]
            )
            
            # Get actual throughput
            actual_throughput = metrics_collector.get_actual_throughput(
                monitor_client, sa.id, start_time, end_time, CONFIG["metrics_interval"]
            )
            
            # Get latency metrics
            latency_metrics = metrics_collector.get_latency_metrics(
                monitor_client, sa.id, start_time, end_time, CONFIG["metrics_interval"]
            )
            
            print(f"    ✓ Actual Avg IOPS: {actual_iops['average_iops'] if actual_iops else 'N/A'}, Peak: {actual_iops['peak_iops'] if actual_iops else 'N/A'}")
            print(f"    ✓ Estimated IOPS: {estimated_iops}, Throughput: {estimated_throughput} MBps")
            
            # Build comprehensive record
            record = {
                # Basic info
                "Timestamp": timestamp,
                "Subscription": sub_name,
                "SubscriptionId": sub_id,
                "ResourceGroup": sa_rg,
                "StorageAccount": sa_name,
                "Location": location,
                "Kind": kind,
                
                # SKU Analysis
                "SKU": sku_name,
                "SKU_Tier": sku_details.get("tier", "N/A") if sku_details else "N/A",
                "SKU_Replication": sku_details.get("replication", "N/A") if sku_details else "N/A",
                "SKU_Description": sku_details.get("description", "N/A") if sku_details else "N/A",
                "SKU_UseCase": sku_details.get("use_case", "N/A") if sku_details else "N/A",
                "SKU_MaxIOPS": sku_details.get("max_iops", "N/A") if sku_details else "N/A",
                "SKU_MaxThroughputMBps": sku_details.get("max_throughput_mbps", "N/A") if sku_details else "N/A",
                
                # Capacity
                "UsedCapacityGB": used_capacity_gb,
                "EstimatedIOPS": estimated_iops,
                "EstimatedThroughputMBps": estimated_throughput,
                
                # Actual IOPS Metrics
                "Actual_AvgIOPS": actual_iops['average_iops'] if actual_iops else "N/A",
                "Actual_PeakIOPS": actual_iops['peak_iops'] if actual_iops else "N/A",
                "Actual_AvgReadIOPS": actual_iops['average_read_iops'] if actual_iops else "N/A",
                "Actual_AvgWriteIOPS": actual_iops['average_write_iops'] if actual_iops else "N/A",
                "Actual_TotalTransactions": actual_iops['total_transactions'] if actual_iops else "N/A",
                "Actual_MaxTransactionsPerInterval": actual_iops['max_transactions_per_interval'] if actual_iops else "N/A",
                
                # Actual Throughput Metrics
                "Actual_AvgIngressMBps": actual_throughput['average_ingress_mbps'] if actual_throughput else "N/A",
                "Actual_AvgEgressMBps": actual_throughput['average_egress_mbps'] if actual_throughput else "N/A",
                "Actual_PeakIngressMBps": actual_throughput['peak_ingress_mbps'] if actual_throughput else "N/A",
                "Actual_PeakEgressMBps": actual_throughput['peak_egress_mbps'] if actual_throughput else "N/A",
                "Actual_TotalIngressGB": actual_throughput['total_ingress_gb'] if actual_throughput else "N/A",
                "Actual_TotalEgressGB": actual_throughput['total_egress_gb'] if actual_throughput else "N/A",
                
                # Latency Metrics
                "Latency_AvgE2EMS": latency_metrics['avg_e2e_latency_ms'],
                "Latency_MaxE2EMS": latency_metrics['max_e2e_latency_ms'],
                "Latency_MinE2EMS": latency_metrics['min_e2e_latency_ms'],
                "Latency_AvgServerMS": latency_metrics['avg_server_latency_ms'],
                "Latency_MaxServerMS": latency_metrics['max_server_latency_ms'],
                "Latency_NetworkMS": latency_metrics['network_latency_ms'],
                
                # IOPS Utilization
                "IOPS_Utilization_Percent": round((actual_iops['average_iops'] / estimated_iops * 100), 2) if actual_iops and isinstance(estimated_iops, (int, float)) and estimated_iops > 0 else "N/A",
                "Throughput_Utilization_Percent": round((actual_throughput['average_ingress_mbps'] / estimated_throughput * 100), 2) if actual_throughput and isinstance(estimated_throughput, (int, float)) and estimated_throughput > 0 else "N/A",
                
                # Performance Recommendations
                "Performance_Health": "Healthy" if (actual_iops and actual_iops['average_iops'] < estimated_iops * 0.8) else "Concerning" if actual_iops and actual_iops['average_iops'] > estimated_iops * 0.8 else "Unknown",
                "Recommendation": cls._get_recommendation(sku_name, actual_iops, estimated_iops, actual_throughput, estimated_throughput) if actual_iops else "Insufficient data",
            }
            
            subscription_records.append(record)
            all_records.append(record)
            total_accounts_processed += 1
            
            # Save checkpoint
            checkpoint.add_records([record])
            checkpoint.mark_account_completed(sub_id, sa_name)
            
            print(f"    ✓ Checkpoint saved (total records: {len(all_records)})")
        
        checkpoint.mark_subscription_completed(sub_id, sub_name)
        print(f"\n  ✓ Completed subscription: {sub_name} ({len(subscription_records)} accounts processed)\n")
    
    # Final export
    if not all_records:
        print("No data collected. Check permissions and subscriptions.")
        return
    
    print("="*70)
    print("Finalizing report...")
    print("="*70)
    
    df = pd.DataFrame(all_records)
    
    # Export
    df.to_csv(CONFIG["output_csv"], index=False, encoding="utf-8-sig")
    print(f"✓ CSV: {CONFIG['output_csv']}")
    
    # Create Excel with multiple sheets for different analyses
    with pd.ExcelWriter(CONFIG["output_excel"], engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Complete Report", index=False)
        
        # IOPS Analysis sheet
        iops_cols = ["StorageAccount", "SKU", "UsedCapacityGB", "EstimatedIOPS", 
                     "Actual_AvgIOPS", "Actual_PeakIOPS", "IOPS_Utilization_Percent",
                     "Performance_Health", "Recommendation"]
        iops_df = df[[c for c in iops_cols if c in df.columns]]
        iops_df.to_excel(writer, sheet_name="IOPS Analysis", index=False)
        
        # Throughput Analysis sheet
        throughput_cols = ["StorageAccount", "SKU", "EstimatedThroughputMBps",
                          "Actual_AvgIngressMBps", "Actual_PeakIngressMBps",
                          "Throughput_Utilization_Percent"]
        throughput_df = df[[c for c in throughput_cols if c in df.columns]]
        throughput_df.to_excel(writer, sheet_name="Throughput Analysis", index=False)
        
        # Latency Analysis sheet
        latency_cols = ["StorageAccount", "SKU", "Latency_AvgE2EMS", 
                       "Latency_AvgServerMS", "Latency_NetworkMS"]
        latency_df = df[[c for c in latency_cols if c in df.columns]]
        latency_df.to_excel(writer, sheet_name="Latency Analysis", index=False)
    
    print(f"✓ Excel: {CONFIG['output_excel']}")
    
    # Print summary
    print("\n" + "="*70)
    print("REPORT SUMMARY")
    print("="*70)
    print(f"Total Accounts: {len(df)}")
    print(f"Average IOPS Utilization: {df['IOPS_Utilization_Percent'].mean() if 'IOPS_Utilization_Percent' in df.columns else 'N/A'}%")
    healthy_count = df[df['Performance_Health'] == "Healthy"].shape[0] if 'Performance_Health' in df.columns else 0
    concerning_count = df[df['Performance_Health'] == "Concerning"].shape[0] if 'Performance_Health' in df.columns else 0
    print(f"Performance Health: {healthy_count} Healthy, {concerning_count} Concerning")
    print("="*70)
    
    checkpoint.clear()
    print("\n✓ Checkpoint cleared - report completed successfully")
    
    return df

@staticmethod
def _get_recommendation(sku_name, actual_iops, estimated_iops, actual_throughput, estimated_throughput):
    """Generate performance recommendation based on metrics."""
    if not actual_iops or not isinstance(estimated_iops, (int, float)):
        return "Insufficient data for recommendation"
    
    iops_util = (actual_iops['average_iops'] / estimated_iops) * 100 if estimated_iops > 0 else 0
    
    if iops_util > 90:
        return "UPGRADE SKU - IOPS utilization > 90%. Consider upgrading to higher performance tier"
    elif iops_util > 75:
        return "MONITOR - IOPS utilization > 75%. Growth may require upgrade soon"
    elif iops_util < 30:
        return "CONSIDER DOWNGRADE - IOPS utilization < 30% for cost optimization"
    else:
        return "OPTIMAL - Performance is within healthy range"

if __name__ == "__main__":
    import argparse
    parser = argparse.ArgumentParser(description="Azure Storage Comprehensive Performance Report")
    parser.add_argument("--hours", type=int, default=24, help="Lookback hours for metrics")
    parser.add_argument("--subs", nargs="+", default=[], help="Subscription IDs to scan")
    parser.add_argument("--interval", default="PT1H", choices=["PT1H", "PT5M", "PT15M"], help="Metrics interval")
    parser.add_argument("--resume", action="store_true", help="Resume from checkpoint")
    parser.add_argument("--clear-checkpoint", action="store_true", help="Clear checkpoint")
    
    args = parser.parse_args()
    
    checkpoint_file = "storage_comprehensive_checkpoint.pkl"
    if args.clear_checkpoint:
        if os.path.exists(checkpoint_file):
            os.remove(checkpoint_file)
            print("✓ Checkpoint cleared")
        if not args.resume and len(sys.argv) == 2:
            sys.exit(0)
    
    CONFIG["metrics_lookback_hours"] = args.hours
    CONFIG["target_subscriptions"] = args.subs
    CONFIG["metrics_interval"] = args.interval
    CONFIG["resume_mode"] = args.resume
    CONFIG["checkpoint_file"] = checkpoint_file
    
    collect_storage_report()