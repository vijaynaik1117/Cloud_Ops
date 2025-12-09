import json
import pandas as pd
from datetime import datetime
from azure.identity import DeviceCodeCredential
from azure.mgmt.resourcegraph import ResourceGraphClient
from azure.mgmt.resourcegraph.models import QueryRequest
from azure.mgmt.storage import StorageManagementClient
from azure.storage.blob import BlobServiceClient
from azure.storage.fileshare import ShareServiceClient
from azure.data.tables import TableServiceClient
from azure.core.credentials import AzureNamedKeyCredential
from azure.storage.queue import QueueServiceClient

# ---------------------------
# Authenticate
# ---------------------------
print("Authenticating via Device Login...")
credential = DeviceCodeCredential()

# ---------------------------
# Output files
# ---------------------------
output_csv_file = r"C:\Users\NaikVija\Scripts\storage_inventory_py13_detailed.csv"
output_json_file = r"C:\Users\NaikVija\Scripts\storage_inventory_py13_detailed.json"

# ---------------------------
# Resource Graph client to get all storage accounts
# ---------------------------
rg_client = ResourceGraphClient(credential)
query = """
Resources
| where type == "microsoft.storage/storageaccounts"
| project name, id, subscriptionId, resourceGroup, location, sku, kind, tags
"""
request = QueryRequest(query=query, subscriptions=[], options={"top": 50000})
response = rg_client.resources(request)
storage_accounts = response.data
print(f"Found {len(storage_accounts)} storage accounts across all subscriptions")

# ---------------------------
# Collect inventory
# ---------------------------
inventory = []

for sa in storage_accounts:
    sub_id = sa['subscriptionId']
    rg = sa['resourceGroup']
    sa_name = sa['name']
    location = sa['location']
    sku = getattr(sa, 'sku', {}).get('name', None)
    kind = getattr(sa, 'kind', None)
    tags = getattr(sa, 'tags', None)

    storage_client = StorageManagementClient(credential, sub_id)

    # Get account keys
    try:
        keys = storage_client.storage_accounts.list_keys(rg, sa_name)
        key = keys.keys[0].value
    except Exception as e:
        print(f"Failed to get keys for {sa_name}: {e}")
        continue

    # ---------------------------
    # Initialize service clients
    # ---------------------------
    blob_service = BlobServiceClient(f"https://{sa_name}.blob.core.windows.net", credential=key)
    file_service = ShareServiceClient(f"https://{sa_name}.file.core.windows.net", credential=key)
    named_key_credential = AzureNamedKeyCredential(name=sa_name, key=key)
    table_service = TableServiceClient(
        endpoint=f"https://{sa_name}.table.core.windows.net",
        credential=named_key_credential
    )
    queue_service = QueueServiceClient(f"https://{sa_name}.queue.core.windows.net", credential=key)

    # ---------------------------
    # Collect blob/container details
    # ---------------------------
    container_count = blob_count = blob_capacity_gb = 0
    blob_details = []
    try:
        containers = list(blob_service.list_containers())
        container_count = len(containers)
        for c in containers:
            container_client = blob_service.get_container_client(c.name)
            blobs = list(container_client.list_blobs())
            count = len(blobs)
            size_gb = sum(b.size for b in blobs) / (1024**3)
            blob_count += count
            blob_capacity_gb += size_gb
            blob_details.append({
                "ContainerName": c.name,
                "BlobCount": count,
                "BlobSizeGB": round(size_gb, 3)
            })
    except:
        pass

    # ---------------------------
    # Collect file share details
    # ---------------------------
    file_share_count = file_capacity_gb = 0
    file_details = []
    try:
        shares = list(file_service.list_shares())
        file_share_count = len(shares)
        for fs in shares:
            quota_gb = fs.properties.quota
            file_capacity_gb += quota_gb / 1024
            # List files per share (optional: could be large)
            share_client = file_service.get_share_client(fs.name)
            files = list(share_client.list_directories_and_files())
            file_count = len(files)
            file_details.append({
                "ShareName": fs.name,
                "FileCount": file_count,
                "QuotaGB": quota_gb / 1024
            })
    except:
        pass

    # ---------------------------
    # Table and Queue counts
    # ---------------------------
    try:
        tables = list(table_service.list_tables())
        table_count = len(tables)
    except:
        table_count = 0

    try:
        queues = list(queue_service.list_queues())
        queue_count = len(queues)
    except:
        queue_count = 0

    used_capacity_gb = blob_capacity_gb + file_capacity_gb

    inventory.append({
        "Timestamp": datetime.utcnow().isoformat(),
        "SubscriptionId": sub_id,
        "ResourceGroup": rg,
        "StorageAccount": sa_name,
        "Location": location,
        "SKU": sku,
        "Kind": kind,
        "Tags": tags,
        "ContainerCount": container_count,
        "BlobCount": blob_count,
        "BlobCapacityGB": round(blob_capacity_gb, 3),
        "BlobDetails": blob_details,
        "FileShareCount": file_share_count,
        "FileShareCapacityGB": round(file_capacity_gb, 3),
        "FileShareDetails": file_details,
        "TableCount": table_count,
        "QueueCount": queue_count,
        "UsedCapacityGB": round(used_capacity_gb, 3)
    })

# ---------------------------
# Save CSV + JSON
# ---------------------------
df = pd.DataFrame(inventory)
df.to_csv(output_csv_file, index=False)
with open(output_json_file, "w") as f:
    json.dump(inventory, f, indent=4)

print(f"Detailed storage inventory saved to:\nCSV: {output_csv_file}\nJSON: {output_json_file}")
