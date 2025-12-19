
from azure.identity import DefaultAzureCredential
from azure.mgmt.resource import SubscriptionClient
from azure.mgmt.storage import StorageManagementClient
from azure.monitor.query import MetricsQueryClient
import csv
from datetime import datetime

credential = DefaultAzureCredential()
subscription_client = SubscriptionClient(credential)
metrics_client = MetricsQueryClient(credential)

output_file = "storage_metrics.csv"

with open(output_file, "w", newline="") as csvfile:
    writer = csv.writer(csvfile)
    writer.writerow([
        "Timestamp","Subscription","ResourceGroup","StorageAccount","Location","SKU","Kind","AccessTier",
        "ContainerCount","BlobCount","FileShareCount","TableCount","QueueCount",
        "UsedCapacityGB","AllocatedCapacityGB","UtilizationPercent",
        "Transactions","SuccessE2ELatencyMs","SuccessServerLatencyMs","AvailabilityPercent"
    ])

    for sub in subscription_client.subscriptions.list():
        sub_id = sub.subscription_id
        storage_client = StorageManagementClient(credential, sub_id)

        for rg in storage_client.resource_groups.list():
            for account in storage_client.storage_accounts.list_by_resource_group(rg.name):
                # Fetch properties
                props = storage_client.storage_accounts.get_properties(rg.name, account.name)
                # Fetch capacity & counts (via Blob/File/Table APIs)
                # Fetch metrics using metrics_client.query_resource(...)
                # Calculate utilization
                # Append row to CSV
