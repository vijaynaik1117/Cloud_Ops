import csv
import json
import subprocess
import datetime
import pandas as pd
import time

# -------------------------------------------------------------
# Azure CLI path (your machine)
# -------------------------------------------------------------
AZ = r"C:\Program Files (x86)\Microsoft SDKs\Azure\CLI2\wbin\az.cmd"

def run_az(cmd):
    """Run Azure CLI and return JSON output."""
    full_cmd = [AZ] + cmd + ["-o", "json"]
    try:
        result = subprocess.run(full_cmd, capture_output=True, text=True)
        if result.returncode != 0:
            return {"error": result.stderr}
        return json.loads(result.stdout)
    except Exception as e:
        return {"error": str(e)}

# -------------------------------------------------------------
# Login using device authentication
# -------------------------------------------------------------
print("\n🔐 Logging in using device code...")
subprocess.run([AZ, "login", "--use-device-code"])

# -------------------------------------------------------------
# Input/Output Files
# -------------------------------------------------------------
INPUT_FILE = r"C:\Users\NaikVija\Scripts\storage_accounts_report.csv"
OUTPUT_FILE = r"C:\Users\NaikVija\Scripts\storage_inventory_report_v1.csv"

df = pd.read_csv(INPUT_FILE)
results = []

# -------------------------------------------------------------
# Start Inventory Processing
# -------------------------------------------------------------
print("\n🚀 Starting Storage Inventory Collection...\n")

for _, row in df.iterrows():

    sub_id = row["SubscriptionId"]
    sub_name = row["SubscriptionName"]
    rg = row["ResourceGroup"]
    sa = row["StorageAccountName"]

    print(f"\n📦 Processing Storage Account: {sa} | Subscription: {sub_id}")

    subprocess.run([AZ, "account", "set", "--subscription", sub_id])

    # --------------------------- STORAGE INFO ----------------------------
    sa_info = run_az(["storage", "account", "show", "-g", rg, "-n", sa])

    if "error" in sa_info:
        print(f"❌ Error: {sa_info['error']}")
        continue

    location = sa_info.get("location", "")
    sku = sa_info.get("sku", {}).get("name", "")
    kind = sa_info.get("kind", "")
    access_tier = sa_info.get("accessTier", "")
    provisioning = sa_info.get("provisioningState", "")
    primary_location = sa_info.get("primaryLocation", "")
    secondary_location = sa_info.get("secondaryLocation", "")
    last_modified = sa_info.get("lastGeoFailoverTime", "")

    # -------------------- CONTAINER COUNT --------------------------
    containers = run_az([
        "storage", "container", "list",
        "--account-name", sa,
        "--auth-mode", "login"
    ])
    container_count = len(containers) if isinstance(containers, list) else 0

    # -------------------- BLOB COUNT --------------------------
    blob_count = 0
    if isinstance(containers, list):
        for c in containers:
            cname = c["name"]
            blobs = run_az([
                "storage", "blob", "list",
                "--account-name", sa,
                "--container-name", cname,
                "--auth-mode", "login"
            ])
            if isinstance(blobs, list):
                blob_count += len(blobs)

    # -------------------- FILESHARE COUNT --------------------------
    fileshares = run_az([
        "storage", "share-rm", "list",
        "-g", rg,
        "--storage-account", sa
    ])
    fileshare_count = len(fileshares) if isinstance(fileshares, list) else 0

    # -------------------- QUEUE COUNT --------------------------
    queues = run_az([
        "storage", "queue", "list",
        "--account-name", sa,
        "--auth-mode", "login"
    ])
    queue_count = len(queues) if isinstance(queues, list) else 0

    # -------------------- TABLE COUNT --------------------------
    tables = run_az([
        "storage", "table", "list",
        "--account-name", sa,
        "--auth-mode", "login"
    ])
    table_count = len(tables) if isinstance(tables, list) else 0

    # -------------------- METRICS FUNCTION --------------------------
    def metric(name, agg="Average"):
        m = run_az([
            "monitor", "metrics", "list",
            "--resource", sa,
            "--resource-group", rg,
            "--resource-type", "Microsoft.Storage/storageAccounts",
            "--metric", name,
            "--aggregation", agg
        ])
        try:
            return m["value"][0]["timeseries"][0]["data"][-1].get(agg.lower(), 0)
        except:
            return 0

    used = metric("UsedCapacity") / (1024 ** 3)
    ingress = metric("Ingress", "Total")
    egress = metric("Egress", "Total")
    transactions = metric("Transactions", "Total")
    latency_e2e = metric("SuccessE2ELatency")
    latency_server = metric("SuccessServerLatency")
    availability = metric("Availability")

    blob_capacity = metric("BlobCapacity") / (1024 ** 3)
    file_capacity = metric("FileCapacity") / (1024 ** 3)
    table_capacity = metric("TableCapacity") / (1024 ** 3)
    queue_capacity = metric("QueueCapacity") / (1024 ** 3)

    available = blob_capacity - used if blob_capacity > 0 else 0
    utilization = round((used / blob_capacity) * 100, 2) if blob_capacity else 0

    # -------------------- ADD TO RESULTS --------------------------
    results.append([
        datetime.datetime.now().isoformat(),
        sub_name,
        sub_id,
        rg,
        sa,
        location,
        sku,
        kind,
        access_tier,
        provisioning,
        primary_location,
        secondary_location,
        container_count,
        blob_count,
        fileshare_count,
        table_count,
        queue_count,
        round(used, 2),
        round(available, 2),
        utilization,
        ingress,
        egress,
        transactions,
        latency_e2e,
        latency_server,
        availability,
        blob_capacity,
        file_capacity,
        table_capacity,
        queue_capacity,
        last_modified,
        ""
    ])

# -------------------------------------------------------------
# SAVE REPORT
# -------------------------------------------------------------
columns = [
    "Timestamp","SubscriptionName","SubscriptionId","ResourceGroup","StorageAccountName",
    "Location","SKU","Kind","AccessTier","ProvisioningState","PrimaryLocation",
    "SecondaryLocation","ContainerCount","BlobCount","FileShareCount","TableCount",
    "QueueCount","UsedCapacityGB","AvailableGB","UtilizationPercent","TotalIngressGB",
    "TotalEgressGB","TransactionCount","SuccessE2ELatencyMs","SuccessServerLatencyMs",
    "AvailabilityPercent","BlobCapacityGB","FileShareCapacityGB","TableCapacityGB",
    "QueueCapacityGB","LastModified","ErrorDetails"
]

pd.DataFrame(results, columns=columns).to_csv(OUTPUT_FILE, index=False)

print("\n✅ REPORT GENERATED SUCCESSFULLY:")
print(OUTPUT_FILE)
print("\n------------------------------------------------------")
