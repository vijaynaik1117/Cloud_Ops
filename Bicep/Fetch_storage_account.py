import pandas as pd
from azure.identity import AzureCliCredential
from azure.mgmt.storage import StorageManagementClient
from azure.mgmt.resource import SubscriptionClient
from datetime import datetime

# ================================
# Configuration
# ================================
INPUT_FILE = r"C:\Users\NaikVija\Scripts\subscriptions.csv"    # or subscriptions.csv
OUTPUT_FILE = r"C:\Users\NaikVija\Scripts\storage_accounts_report.csv"


# ================================
# Login using Device Code
# ================================
def azure_device_login():
    print("\n🔐 Please authenticate using Device Login:")
    print("Running: az login --use-device-code\n")
    
    import os
    os.system("az login --use-device-code")
    
    print("✔ Authentication successful!\n")


# ================================
# Fetch Subscription Names
# ================================
def get_subscription_names(credential):
    sub_client = SubscriptionClient(credential)
    subs = {}
    for sub in sub_client.subscriptions.list():
        subs[sub.subscription_id] = sub.display_name
    return subs


# ================================
# Fetch Storage Accounts
# ================================
def fetch_storage_accounts(subscription_id, subscription_name, credential):
    client = StorageManagementClient(credential, subscription_id)
    accounts = []

    for sa in client.storage_accounts.list():
        rg = sa.id.split("/")[4]  # extract resource group from ID

        accounts.append({
            "Timestamp": datetime.utcnow().isoformat(),
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg,
            "StorageAccountName": sa.name,
            "Location": sa.location,
            "SKU": sa.sku.name,
            "Kind": sa.kind,
            "ProvisioningState": sa.provisioning_state
        })

    return accounts


# ================================
# Main Function
# ================================
def main():
    # Login once using device code
    azure_device_login()

    credential = AzureCliCredential()

    # Read subscription list
    print("📄 Reading subscription list...")
    if INPUT_FILE.endswith(".xlsx"):
        df = pd.read_excel(INPUT_FILE)
    else:
        df = pd.read_csv(INPUT_FILE)

    subscription_ids = df["subscriptionId"].dropna().unique()
    print(f"🔎 Found {len(subscription_ids)} subscriptions.\n")

    # Get subscription names
    sub_names = get_subscription_names(credential)

    all_results = []

    # Loop through each subscription
    for sid in subscription_ids:
        sname = sub_names.get(sid, "Unknown Subscription")
        print(f"➡ Fetching Storage Accounts from: {sname} ({sid})")

        try:
            results = fetch_storage_accounts(sid, sname, credential)
            all_results.extend(results)
        except Exception as ex:
            print(f"❌ Error for subscription {sid}: {ex}")
            continue

    # Export to CSV
    if all_results:
        output_df = pd.DataFrame(all_results)
        output_df.to_csv(OUTPUT_FILE, index=False)
        print(f"\n✅ Report generated: {OUTPUT_FILE}")
    else:
        print("\n⚠ No storage accounts found.")


if __name__ == "__main__":
    main()
