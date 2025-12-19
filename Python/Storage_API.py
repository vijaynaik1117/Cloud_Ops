"""
Full Azure Storage Inventory Script
Requirements:
  - Python 3.12+ (recommended)
  - pip install azure-identity azure-mgmt-resource azure-mgmt-storage azure-storage-blob pandas openpyxl
Usage:
  python storage_inventory_full.py
Outputs:
  Storage_Inventory_Report.csv
  Storage_Inventory_Report.xlsx
"""

import os
from datetime import datetime
import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.resource import SubscriptionClient
from azure.mgmt.storage import StorageManagementClient
from azure.storage.blob import BlobServiceClient


# ---------- CONFIG ----------
CSV_OUT = r"C:\StorageReports\Storage_Inventory_Report.csv"
XLSX_OUT = r"C:\StorageReports\Storage_Inventory_Report.xlsx"
SUBSCRIPTION_FILE = r"C:\StorageReports\Subscriptionlist.xlsx"  # optional; can be empty
# ----------------------------

# Authenticate
credential = DefaultAzureCredential()
subs_client = SubscriptionClient(credential)

def read_subscription_list(path=SUBSCRIPTION_FILE):
    if os.path.exists(path):
        df = pd.read_excel(path)
        if "Subscription" in df.columns:
            return [str(x).strip() for x in df["Subscription"].dropna()]
        else:
            print("[WARN] Column 'Subscription' not found in Excel. Using all subscriptions.")
    # fallback: list all subscriptions
    return [s.subscription_id for s in subs_client.subscriptions.list()]

# List storage accounts in a subscription
def list_storage_accounts(sub_id):
    storage_client = StorageManagementClient(credential, sub_id)
    return list(storage_client.storage_accounts.list())

# Get storage account key
def get_account_key(storage_client, rg, sa_name):
    try:
        keys = storage_client.storage_accounts.list_keys(rg, sa_name)
        if hasattr(keys, "keys") and keys.keys:
            return keys.keys[0].value
        if hasattr(keys, "value") and keys.value:
            return keys.value[0].value
    except:
        return None

# Count blobs in a storage account (best-effort)
def count_blobs(storage_account_name, account_key, containers):
    if not account_key:
        return 0
    try:
        endpoint = f"https://{storage_account_name}.blob.core.windows.net"
        svc = BlobServiceClient(account_url=endpoint, credential=account_key)
        total = 0
        for c in containers:
            cname = c.get("name")
            if not cname:
                continue
            try:
                container_client = svc.get_container_client(cname)
                total += sum(1 for _ in container_client.list_blobs())
            except:
                continue
        return total
    except:
        return 0

def main():
    subscriptions = read_subscription_list()
    print(f"Found {len(subscriptions)} subscriptions to process.")
    output = []

    for sub_id in subscriptions:
        print(f"\nProcessing Subscription: {sub_id}")
        storage_client = StorageManagementClient(credential, sub_id)
        sa_list = list_storage_accounts(sub_id)
        print(f"  Found {len(sa_list)} storage accounts.")

        for sa in sa_list:
            sa_id = sa.id
            sa_name = sa.name
            rg = sa_id.split("/")[4]
            location = getattr(sa, "location", "")
            sku = getattr(sa, "sku", {}).get("name", "")
            kind = getattr(sa, "kind", "")
            access_tier = getattr(sa, "access_tier", "N/A")

            # Attempt to get account key for blob counts
            key = get_account_key(storage_client, rg, sa_name)

            # Count blobs (data-plane)
            blob_count = 0
            containers = []  # empty for now (data-plane requires proper keys)
            if key:
                try:
                    endpoint = f"https://{sa_name}.blob.core.windows.net"
                    svc = BlobServiceClient(account_url=endpoint, credential=key)
                    containers = list(svc.list_containers())
                    blob_count = sum(1 for c in containers for _ in svc.get_container_client(c).list_blobs())
                except:
                    blob_count = 0

            row = {
                "Timestamp": datetime.utcnow().isoformat(),
                "Subscription": sub_id,
                "ResourceGroup": rg,
                "StorageAccount": sa_name,
                "Location": location,
                "SKU": sku,
                "Kind": kind,
                "AccessTier": access_tier,
                "ContainerCount": len(containers),
                "BlobCount": blob_count,
                "FileShareCount": "N/A",  # placeholder
                "TableCount": "N/A",      # placeholder
                "QueueCount": "N/A"       # placeholder
            }
            output.append(row)

    if output:
        os.makedirs(os.path.dirname(CSV_OUT), exist_ok=True)
        df = pd.DataFrame(output)
        df.to_csv(CSV_OUT, index=False)
        df.to_excel(XLSX_OUT, index=False)
        print(f"\nReport saved: {CSV_OUT}, {XLSX_OUT}")
    else:
        print("No data collected.")

if __name__ == "__main__":
    main()
