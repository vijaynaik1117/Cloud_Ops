from azure.identity import DefaultAzureCredential
from azure.mgmt.resource.subscriptions import SubscriptionClient
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.monitor import MonitorManagementClient

from datetime import datetime, timedelta
import pandas as pd

# =========================================================
# CONFIG
# =========================================================

INPUT_FILE  = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\stopped_vm_list.csv"
OUTPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_deallocate_report.csv"

# =========================================================
# AUTHENTICATION
# =========================================================

credential = DefaultAzureCredential()

# =========================================================
# LOAD SUBSCRIPTIONS
# =========================================================

subscription_client = SubscriptionClient(credential)

subscription_map = {}

print("Loading subscriptions...")

for sub in subscription_client.subscriptions.list():

    subscription_map[sub.display_name.lower()] = sub.subscription_id
    subscription_map[sub.subscription_id.lower()] = sub.subscription_id

print(f"Loaded {len(subscription_map)} subscriptions")

# =========================================================
# READ INPUT CSV
# =========================================================

vms = pd.read_csv(INPUT_FILE)

results = []

# =========================================================
# DATE RANGE
# =========================================================

end_time = datetime.utcnow()
start_time = end_time - timedelta(days=90)

# =========================================================
# PROCESS EACH VM
# =========================================================

for _, vm in vms.iterrows():

    vm_name = str(vm["VMName"]).strip()
    sub_input = str(vm["Subscription"]).strip()
    rg = str(vm["ResourceGroup"]).strip()

    print(f"\nChecking VM: {vm_name}")

    try:

        # -------------------------------------------------
        # RESOLVE SUBSCRIPTION
        # -------------------------------------------------

        sub_key = sub_input.lower()

        if sub_key not in subscription_map:

            results.append({
                "VMName": vm_name,
                "Subscription": sub_input,
                "ResourceGroup": rg,
                "OperationName": "Subscription Not Found",
                "EventInitiatedBy": "",
                "Status": "",
                "TimeStamp": ""
            })

            continue

        subscription_id = subscription_map[sub_key]

        # -------------------------------------------------
        # COMPUTE CLIENT
        # -------------------------------------------------

        compute_client = ComputeManagementClient(
            credential,
            subscription_id
        )

        # -------------------------------------------------
        # GET VM
        # -------------------------------------------------

        vm_obj = compute_client.virtual_machines.get(
            rg,
            vm_name
        )

        resource_id = vm_obj.id

        # -------------------------------------------------
        # MONITOR CLIENT
        # -------------------------------------------------

        monitor_client = MonitorManagementClient(
            credential,
            subscription_id
        )

        # -------------------------------------------------
        # FILTER STRING
        # -------------------------------------------------

        filter_string = (
            f"resourceUri eq '{resource_id}'"
        )

        # -------------------------------------------------
        # GET LOGS
        # -------------------------------------------------

        logs = monitor_client.activity_logs.list(
            filter=filter_string,
            select="eventTimestamp,caller,operationName,status"
        )

        found = False

        # -------------------------------------------------
        # FILTER EVENTS IN PYTHON
        # -------------------------------------------------

        for log in logs:

            if not log.event_timestamp:
                continue

            # TIME FILTER
            if log.event_timestamp.replace(tzinfo=None) < start_time:
                continue

            operation = ""

            if log.operation_name:
                operation = log.operation_name.localized_value

            # DEALLOCATE EVENT
            if operation == "Deallocate Virtual Machine":

                found = True

                caller = log.caller if log.caller else ""

                status = ""
                if log.status:
                    status = log.status.localized_value

                results.append({
                    "VMName": vm_name,
                    "Subscription": sub_input,
                    "ResourceGroup": rg,
                    "OperationName": operation,
                    "EventInitiatedBy": caller,
                    "Status": status,
                    "TimeStamp": log.event_timestamp
                })

        # -------------------------------------------------
        # NO EVENT FOUND
        # -------------------------------------------------

        if not found:

            results.append({
                "VMName": vm_name,
                "Subscription": sub_input,
                "ResourceGroup": rg,
                "OperationName": "No Deallocate Event Found",
                "EventInitiatedBy": "",
                "Status": "",
                "TimeStamp": ""
            })

    except Exception as e:

        results.append({
            "VMName": vm_name,
            "Subscription": sub_input,
            "ResourceGroup": rg,
            "OperationName": "Error",
            "EventInitiatedBy": str(e),
            "Status": "",
            "TimeStamp": ""
        })

# =========================================================
# EXPORT REPORT
# =========================================================

df = pd.DataFrame(results)

df.to_csv(OUTPUT_FILE, index=False)

print("\n=================================================")
print("REPORT GENERATED SUCCESSFULLY")
print(f"Output File: {OUTPUT_FILE}")
print("=================================================")