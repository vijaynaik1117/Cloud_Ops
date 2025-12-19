import os
import pandas as pd
from datetime import datetime, timedelta
from azure.identity import AzureCliCredential
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.monitor import MonitorManagementClient

INPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_accounts_report.csv"
OUTPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_full_inventory.csv"


# ============================================================
# Device Login
# ============================================================
def device_login():
    print("🔐 Logging in with Device Code…")
    os.system("az login --use-device-code")
    print("✔ Login completed.\n")


# ============================================================
# Fetch Metrics from Azure Monitor
# ============================================================
def get_metric(monitor_client, resource_id, metric_name):
    try:
        metrics_data = monitor_client.metrics.list(
            resource_id,
            timespan=f"{(datetime.utcnow() - timedelta(hours=1)).isoformat()}/{datetime.utcnow().isoformat()}",
            interval="PT1H",
            metricnames=metric_name,
            aggregation="Average,Total,Count,Maximum,Minimum"
        )

        for metric in metrics_data.value:
            if metric.timeseries and metric.timeseries[0].data:
                data = metric.timeseries[0].data[-1]  # latest data point
                return (
                    data.total or data.average or data.maximum or data.minimum or data.count
                )
        return 0
    except Exception:
        return 0


# ============================================================
# Main Script
# ============================================================
def main():
    device_login()
    credential = AzureCliCredential()

    df = pd.read_csv(INPUT_FILE)
    results = []

    for _, row in df.iterrows():
        subscription_id = row["SubscriptionId"]
        rg = row["ResourceGroup"]
        sa_name = row["StorageAccountName"]
        subscription_name = row["SubscriptionName"]

        print(f"➡ Processing: {subscription_name} | {sa_name}")

        try:
            storage_client = StorageManagementClient(credential, subscription_id)
            monitor_client = MonitorManagementClient(credential, subscription_id)

            sa = storage_client.storage_accounts.get_properties(rg, sa_name)
            resource_id = sa.id

            # ---- Basic Properties ----
            location = sa.location
            sku = sa.sku.name
            kind = sa.kind
            provisioning_state = sa.provisioning_state
            access_tier = getattr(sa, "access_tier", "N/A")
            primary_location = sa.primary_location
            secondary_location = getattr(sa, "secondary_location", "N/A")

            # ---- Capacity Metrics ----
            used_capacity = get_metric(monitor_client, resource_id, "UsedCapacity") or 0
            used_gb = round(used_capacity / 1024 / 1024 / 1024, 2)

            # Storage limit (approximation)
            # Note: Can refine using SKU-specific max limits if needed
            allocated_gb = 5120  # default 5 TB unless configured
            available_gb = round(allocated_gb - used_gb, 2)
            utilization_percent = round((used_gb / allocated_gb) * 100, 2)

            # ---- Blob Metrics ----
            blob_count = get_metric(monitor_client, resource_id, "BlobCount")
            container_count = get_metric(monitor_client, resource_id, "ContainerCount")
            ingress = get_metric(monitor_client, resource_id, "Ingress") / 1024 / 1024 / 1024
            egress = get_metric(monitor_client, resource_id, "Egress") / 1024 / 1024 / 1024
            transactions = get_metric(monitor_client, resource_id, "Transactions")
            e2e_latency = get_metric(monitor_client, resource_id, "SuccessE2ELatency")
            server_latency = get_metric(monitor_client, resource_id, "SuccessServerLatency")
            availability = get_metric(monitor_client, resource_id, "Availability")

            # ---- Table Metrics ----
            table_entity_count = get_metric(monitor_client, resource_id, "TableEntityCount")
            table_capacity = get_metric(monitor_client, resource_id, "TableCapacity") / 1024 / 1024 / 1024

            # ---- Queue Metrics ----
            queue_count = get_metric(monitor_client, resource_id, "QueueMessageCount")
            queue_capacity = get_metric(monitor_client, resource_id, "QueueCapacity") / 1024 / 1024 / 1024

            # ---- File Share Metrics ----
            file_count = get_metric(monitor_client, resource_id, "FileCount")
            file_capacity = get_metric(monitor_client, resource_id, "FileCapacity") / 1024 / 1024 / 1024

            # ---- Final Record ----
            results.append({
                "Timestamp": datetime.utcnow().isoformat(),
                "SubscriptionName": subscription_name,
                "SubscriptionId": subscription_id,
                "ResourceGroup": rg,
                "StorageAccountName": sa_name,
                "Location": location,
                "SKU": sku,
                "Kind": kind,
                "AccessTier": access_tier,
                "ProvisioningState": provisioning_state,
                "PrimaryLocation": primary_location,
                "SecondaryLocation": secondary_location,

                "ContainerCount": container_count,
                "BlobCount": blob_count,
                "FileShareCount": file_count,
                "TableCount": table_entity_count,
                "QueueCount": queue_count,

                "UsedCapacityGB": used_gb,
                "AvailableGB": available_gb,
                "UtilizationPercent": utilization_percent,

                "TotalIngressGB": round(ingress, 2),
                "TotalEgressGB": round(egress, 2),
                "TransactionCount": transactions,
                "SuccessE2ELatencyMs": e2e_latency,
                "SuccessServerLatencyMs": server_latency,
                "AvailabilityPercent": availability,

                "BlobCapacityGB": round(used_gb, 2),
                "FileShareCapacityGB": round(file_capacity, 2),
                "TableCapacityGB": round(table_capacity, 2),
                "QueueCapacityGB": round(queue_capacity, 2),

                "LastModified": sa.last_modified_time if hasattr(sa, "last_modified_time") else "N/A",
                "ErrorDetails": ""
            })

        except Exception as e:
            print(f"❌ Error for {sa_name}: {e}")
            results.append({
                "SubscriptionId": subscription_id,
                "ResourceGroup": rg,
                "StorageAccountName": sa_name,
                "ErrorDetails": str(e)
            })

    # Export to CSV
    out = pd.DataFrame(results)
    out.to_csv(OUTPUT_FILE, index=False)

    print(f"\n📁 Report generated successfully: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()
