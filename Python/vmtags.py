import pandas as pd
from azure.identity import AzureCliCredential
from azure.mgmt.compute import ComputeManagementClient

input_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_list.csv"
output_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_inventory.csv"

# Azure authentication
credential = AzureCliCredential()
# Read input
df = pd.read_csv(input_file)

results = []

for _, row in df.iterrows():
    vm_name = row["NAME"]
    sub_id = row["SUBSCRIPTION"]
    rg = row["RESOURCE GROUP"]

    try:
        compute_client = ComputeManagementClient(credential, sub_id)

        # -------- Get VM (Full) --------
        vm = compute_client.virtual_machines.get(rg, vm_name)

        # -------- Get VM Instance View (Status) --------
        vm_instance = compute_client.virtual_machines.instance_view(rg, vm_name)

        # -------- VM Status --------
        status = "Unknown"
        for s in vm_instance.statuses:
            if "PowerState" in s.code:
                if "running" in s.code:
                    status = "VM running"
                elif "stopped" in s.code:
                    status = "VM stopped"
                elif "deallocated" in s.code:
                    status = "VM deallocated"

        # -------- Location --------
        location = vm.location

        # -------- OS Detection --------
        if vm.os_profile and vm.os_profile.windows_configuration:
            os_type = "Windows"
        elif vm.os_profile and vm.os_profile.linux_configuration:
            os_type = "Linux"
        elif vm.storage_profile.os_disk.os_type:
            os_type = str(vm.storage_profile.os_disk.os_type)
        else:
            os_type = "Unknown"

        # -------- Tags --------
        tags = vm.tags if vm.tags else {}
        tag_string = "; ".join([f"{k}={v}" for k, v in tags.items()])

        # -------- Extensions --------
        extensions = compute_client.virtual_machine_extensions.list(rg, vm_name)

        ext_list = []
        for ext in extensions:
            ext_list.append(f"{ext.name}({ext.type})")

        extensions_str = "; ".join(ext_list) if ext_list else "None"

        # -------- Final Row --------
        results.append({
            "VM Name": vm_name,
            "Subscription": sub_id,
            "Resource Group": rg,
            "Status": status,
            "Location": location,
            "Operating System": os_type,
            "Tags": tag_string,
            "Extensions": extensions_str
        })

    except Exception as e:
        results.append({
            "VM Name": vm_name,
            "Subscription": sub_id,
            "Resource Group": rg,
            "Status": "Error",
            "Location": "",
            "Operating System": "",
            "Tags": "",
            "Extensions": "",
            "Error": str(e)
        })

# -------- Save Output --------
output_df = pd.DataFrame(results)
output_df.to_csv(output_file, index=False)

print(f"✅ Inventory generated: {output_file}")