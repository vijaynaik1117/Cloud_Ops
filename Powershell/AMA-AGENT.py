import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.resource import SubscriptionClient

# ================= CONFIG =================
DRY_RUN = True   # CHANGE TO False TO EXECUTE
INPUT_EXCEL = "vm_list.xlsx"
CSV_REPORT = "ama_removal_report.csv"
EXCEL_REPORT = "ama_removal_report.xlsx"
# =========================================

credential = DefaultAzureCredential()
sub_client = SubscriptionClient(credential)

# Build subscription name -> ID map
sub_map = {sub.display_name: sub.subscription_id for sub in sub_client.subscriptions.list()}

df = pd.read_excel(INPUT_EXCEL)
results = []

for _, row in df.iterrows():
    vm_name = row["vmname"]
    rg_name = row["resourcegroup"]
    sub_name = row["subscription"]

    result = {
        "VMName": vm_name,
        "Subscription": sub_name,
        "ResourceGroup": rg_name,
        "OSType": "",
        "AMA_Present": "",
        "ActionTaken": "",
        "Status": "",
        "Message": ""
    }

    try:
        if sub_name not in sub_map:
            raise Exception("Subscription not found")

        compute_client = ComputeManagementClient(
            credential, sub_map[sub_name]
        )

        vm = compute_client.virtual_machines.get(rg_name, vm_name)
        os_type = vm.storage_profile.os_disk.os_type
        result["OSType"] = str(os_type)

        extensions = list(
            compute_client.virtual_machine_extensions.list(rg_name, vm_name)
        )

        ama_present = any(
            ext.name in ["AzureMonitorWindowsAgent", "AzureMonitorLinuxAgent"]
            for ext in extensions
        )

        if not ama_present:
            result.update({
                "AMA_Present": "No",
                "ActionTaken": "Skipped",
                "Status": "Success",
                "Message": "AMA not present"
            })
            results.append(result)
            continue

        result["AMA_Present"] = "Yes"

        if os_type.value.lower() == "windows":
            legacy_agent = "MicrosoftMonitoringAgent"
        else:
            legacy_agent = "OMSAgentForLinux"

        legacy_exists = any(ext.name == legacy_agent for ext in extensions)

        if not legacy_exists:
            result.update({
                "ActionTaken": "No legacy agent found",
                "Status": "Success",
                "Message": "Nothing to remove"
            })
            results.append(result)
            continue

        if DRY_RUN:
            result.update({
                "ActionTaken": f"Dry-Run (Would remove {legacy_agent})",
                "Status": "Preview",
                "Message": "No changes made"
            })
        else:
            compute_client.virtual_machine_extensions.begin_delete(
                rg_name, vm_name, legacy_agent
            ).wait()

            result.update({
                "ActionTaken": f"Removed {legacy_agent}",
                "Status": "Success",
                "Message": "Extension removed"
            })

    except Exception as e:
        result.update({
            "Status": "Failed",
            "Message": str(e)
        })

    results.append(result)

# Export reports
report_df = pd.DataFrame(results)
report_df.to_csv(CSV_REPORT, index=False)
report_df.to_excel(EXCEL_REPORT, index=False)

print("======================================")
print("Execution completed")
print(f"CSV Report   : {CSV_REPORT}")
print(f"Excel Report : {EXCEL_REPORT}")
