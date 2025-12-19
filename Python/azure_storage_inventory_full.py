import pandas as pd
import json
import datetime
from azure.identity import DefaultAzureCredential
from azure.mgmt.storage import StorageManagementClient
from azure.storage.blob import BlobServiceClient
from azure.mgmt.monitor import MonitorManagementClient
from azure.core.exceptions import AzureError

# -----------------------------
# Config
# -----------------------------
INPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_input.csv"
CSV_OUTPUT = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_inventory_output.csv"
JSON_OUTPUT = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_inventory_output.json"

credential = DefaultAzureCredential()

# -----------------------------
# Read Input File
# -----------------------------
df_storage_list = pd.read_csv(INPUT_FILE)

results = []

# -----------------------------
# Helper: Get Storage Metrics
# -----------------------------
def get_storage_metrics(subscription_id, resource_group, account_name):
    try:
        monitor_client = MonitorManagementClient(credential, subscription_id)

        # Metric names in Azure Monitor for Storage accounts
        metric_names = [
            "UsedCapacity",
            "TransactionCount",
            "Availability",
            "SuccessE2ELatency",
            "SuccessServerLatency",
            "Ingress",
            "Egress"
        ]

        metrics_data = {}
        metrics = monitor_client.metrics.list(
            resource_uri=f"/subscriptions/{subscription_id}/resourceGroups/{resource_group}/providers/Microsoft.Storage/storageAccounts/{account_name}",
            metricnames=",".join(metric_names),
            timespan="24h"
        )
        
        for metric in metrics.value:
            if metric.timeseries and metric.timeseries[0].data:
                latest = metric.timeseries[0].data[-1]
                metrics_data[metric.name.value] = latest.total or latest.average or latest.maximum or latest.minimum
            else:
                metrics_data[metric.name.value] = None

        return metrics_data
    except AzureError as ex:
        return {"Error": str(ex)}

# -----------------------------
# Main Loop
# -----------------------------
for idx, row in df_storage_list.iterrows():
    subscription_id = row["SubscriptionId"]
    resource_group = row["ResourceGroup"]
    account_name = row["StorageAccountName"]

    print(f"Processing: {subscription_id} | {resource_group} | {account_name}")

    error_details = ""
    try:
        storage_client = StorageManagementClient(credential, subscription_id)
        acct = storage_client.storage_accounts.get_properties(resource_group, account_name)

        # Location, SKU, Type, State
        location = acct.location
        sku = acct.sku.name
        kind = acct.kind
        access_tier = acct.access_tier if hasattr(acct, "access_tier") else None
        provisioning_state = acct.provisioning_state
        primary_location = acct.primary_location
        secondary_location = acct.secondary_location or None

        # Container, FileShare, Table, Queue Count
        blob_service = BlobServiceClient(
            f"https://{account_name}.blob.core.windows.net/",
            credential=credential
        )

        # -----------------------------
        # Counts
        # -----------------------------
        container_count = len(list(blob_service.list_containers()))

        # Blob Count → this can be heavy; here we count top-level blobs only
        blob_count = 0
        for container in blob_service.list_containers():
            container_client = blob_service.get_container_client(container.name)
            blob_count += len(list(container_client.list_blobs()))

        # File Shares, Tables, Queues
        file_share_count = len(list(storage_client.file_shares.list(resource_group, account_name)))
        table_count = len(list(storage_client.table.list(resource_group, account_name)))
        queue_count = len(list(storage_client.queue.list(resource_group, account_name)))

        # -----------------------------
        # Metrics (UsedCapacity, Latency, Availability, etc.)
        # -----------------------------
        metrics = get_storage_metrics(subscription_id, resource_group, account_name)

        # Capacity used and available
        used_gb = (metrics.get("UsedCapacity") or 0) / 1024 / 1024 / 1024
        total_capacity_gb = 5000  # Storage accounts usually scale dynamically; placeholder
        available_gb = total_capacity_gb - used_gb
        utilization_percent = round((used_gb / total_capacity_gb) * 100, 2)

        # Last modified
        last_modified = acct.last_geo_failover_time or datetime.datetime.utcnow()

    except Exception as ex:
        error_details = str(ex)
        results.append({
            "Timestamp": datetime.datetime.utcnow(),
            "SubscriptionName": None,
            "SubscriptionId": subscription_id,
            "ResourceGroup": resource_group,
            "StorageAccountName": account_name,
            "Location": None, "SKU": None, "Kind": None,
            "AccessTier": None, "ProvisioningState": None,
            "PrimaryLocation": None, "SecondaryLocation": None,
            "ContainerCount": None, "BlobCount": None,
            "FileShareCount": None, "TableCount": None, "QueueCount": None,
            "UsedCapacityGB": None, "AvailableGB": None,
            "UtilizationPercent": None,
            "TotalIngressGB": None, "TotalEgressGB": None,
            "TransactionCount": None,
            "SuccessE2ELatencyMs": None,
            "SuccessServerLatencyMs": None,
            "AvailabilityPercent": None,
            "BlobCapacityGB": None,
            "FileShareCapacityGB": None,
            "TableCapacityGB": None,
            "QueueCapacityGB": None,
            "LastModified": None,
            "ErrorDetails": error_details
        })
        continue

    # -----------------------------
    # Build result row
    # -----------------------------
    results.append({
        "Timestamp": datetime.datetime.utcnow(),
        "SubscriptionName": None,
        "SubscriptionId": subscription_id,
        "ResourceGroup": resource_group,
        "StorageAccountName": account_name,
        "Location": location,
        "SKU": sku,
        "Kind": kind,
        "AccessTier": access_tier,
        "ProvisioningState": provisioning_state,
        "PrimaryLocation": primary_location,
        "SecondaryLocation": secondary_location,
        "ContainerCount": container_count,
        "BlobCount": blob_count,
        "FileShareCount": file_share_count,
        "TableCount": table_count,
        "QueueCount": queue_count,
        "UsedCapacityGB": used_gb,
        "AvailableGB": available_gb,
        "UtilizationPercent": utilization_percent,
        "TotalIngressGB": (metrics.get("Ingress") or 0) / (1024 * 1024 * 1024),
        "TotalEgressGB": (metrics.get("Egress") or 0) / (1024 * 1024 * 1024),
        "TransactionCount": metrics.get("TransactionCount"),
        "SuccessE2ELatencyMs": metrics.get("SuccessE2ELatency"),
        "SuccessServerLatencyMs": metrics.get("SuccessServerLatency"),
        "AvailabilityPercent": metrics.get("Availability"),
        "BlobCapacityGB": None,
        "FileShareCapacityGB": None,
        "TableCapacityGB": None,
        "QueueCapacityGB": None,
        "LastModified": last_modified,
        "ErrorDetails": error_details
    })

# -----------------------------
# Save Output
# -----------------------------
df_out = pd.DataFrame(results)
df_out.to_csv(CSV_OUTPUT, index=False)
df_out.to_json(JSON_OUTPUT, orient="records", indent=4)

print(f"\nCSV saved to: {CSV_OUTPUT}")
print(f"JSON saved to: {JSON_OUTPUT}")
print("\nCompleted Storage Inventory Collection.")
