import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.core.exceptions import ResourceNotFoundError

# Path to Excel file
EXCEL_PATH = r"C:\Scripts\vm_list.xlsx"

# Read Excel
df = pd.read_excel(EXCEL_PATH)

credential = DefaultAzureCredential()

for _, row in df.iterrows():

    vm_name = row["vmname"]
    subscription_id = row["subscription"]
    resource_group = row["resourcegroup"]

    print("-" * 60)
    print(f"Processing VM: {vm_name} | RG: {resource_group} | SUB: {subscription_id}")

    compute_client = ComputeManagementClient(
        credential=credential,
        subscription_id=subscription_id
    )

    # Get VM
    try:
        vm = compute_client.virtual_machines.get(resource_group, vm_name)
    except ResourceNotFoundError:
        print("VM not found. Skipping.")
        continue

    os_type = vm.storage_profile.os_disk.os_type.value
    print(f"OS Type: {os_type}")

    # Get VM extensions
    extensions = list(
        compute_client.virtual_machine_extensions.list(resource_group, vm_name)
    )

    extension_names = [ext.name for ext in extensions]

    # Check for Azure Monitor Agent (AMA)
    if "AzureMonitorWindowsAgent" not in extension_names:
        print("AzureMonitorWindowsAgent NOT found. Skipping legacy agent removal.")
        continue

    print("AzureMonitorWindowsAgent found.")

    # Windows VM logic
    if os_type.lower() == "windows":
        if "MicrosoftMonitoringAgent" in extension_names:
            print("Removing MicrosoftMonitoringAgent...")
            compute_client.virtual_machine_extensions.begin_delete(
                resource_group,
                vm_name,
                "MicrosoftMonitoringAgent"
            ).wait()
        else:
            print("MicrosoftMonitoringAgent not present. Nothing to remove.")

    # Linux VM logic
    elif os_type.lower() == "linux":
        if "OMSAgentForLinux" in extension_names:
            print("Removing OMSAgentForLinux...")
            compute_client.virtual_machine_extensions.begin_delete(
                resource_group,
                vm_name,
                "OMSAgentForLinux"
            ).wait()
        else:
            print("OMSAgentForLinux not present. Nothing to remove.")

    else:
        print("Unknown OS type. Skipping.")

print("\nCompleted VM scan and cleanup.")
