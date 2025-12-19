import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.resource import SubscriptionClient

# ---------- CONFIG ----------
INPUT_CSV = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\subscriptions.csv"
OUTPUT_CSV = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\subscription_owner_report.csv"
TAG_NAME = "Owner"
# ----------------------------

credential = DefaultAzureCredential()
sub_client = SubscriptionClient(credential)

# Load input CSV
subs_df = pd.read_csv(INPUT_CSV)

results = []

# Fetch all subscriptions once
all_subscriptions = list(sub_client.subscriptions.list())

for _, row in subs_df.iterrows():
    sub_name_input = row["SubscriptionName"]
    matched_sub = None

    for sub in all_subscriptions:
        if sub.display_name == sub_name_input:
            matched_sub = sub
            break

    if not matched_sub:
        results.append({
            "SubscriptionName": sub_name_input,
            "SubscriptionId": "NOT_FOUND",
            "Owner": "NOT_FOUND"
        })
        continue

    tags = matched_sub.tags or {}
    owner = tags.get(TAG_NAME, "NOT_TAGGED")

    results.append({
        "SubscriptionName": matched_sub.display_name,
        "SubscriptionId": matched_sub.subscription_id,
        "Owner": owner
    })

# Write output
output_df = pd.DataFrame(results)
output_df.to_csv(OUTPUT_CSV, index=False)

print(f"Report generated: {OUTPUT_CSV}")
