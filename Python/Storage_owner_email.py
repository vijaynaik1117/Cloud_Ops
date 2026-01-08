import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.resource import SubscriptionClient

# ---------------- CONFIG ----------------
INPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_account_list.xlsx"
OUTPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_account_Email_list.xlsx"  # overwrite same file
TAG_NAME = "Owner"
# ----------------------------------------

# Azure auth
credential = DefaultAzureCredential()
sub_client = SubscriptionClient(credential)

# Read Excel
df = pd.read_excel(INPUT_FILE)

# Fetch all subscriptions once (efficient)
subscriptions = {s.subscription_id: s for s in sub_client.subscriptions.list()}

owners = []

for _, row in df.iterrows():
    sub_id = row["SubscriptionId"]

    if sub_id in subscriptions:
        tags = subscriptions[sub_id].tags or {}
        owner = tags.get(TAG_NAME, "NOT_TAGGED")
    else:
        owner = "SUBSCRIPTION_NOT_FOUND"

    owners.append(owner)

# Add Owner column
df["Owner"] = owners

# Save back to same file
df.to_excel(OUTPUT_FILE, index=False)

print("Owner tag extraction completed successfully.")
