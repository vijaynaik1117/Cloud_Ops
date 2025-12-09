import os
import json
import pandas as pd
from azure.identity import DeviceCodeCredential
from azure.mgmt.resourcegraph import ResourceGraphClient
from azure.mgmt.resourcegraph.models import QueryRequest
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.network import NetworkManagementClient

# ---------------------------
# Authentication (Device Login)
# ---------------------------
print("Authenticating via Device Login...")
credential = DeviceCodeCredential()

# ---------------------------
# Input/Output files
# ---------------------------
vm_excel_file = r"C:\Users\NaikVija\Scripts\vm_list.xlsx"
output_csv_file = r"C:\Users\NaikVija\Scripts\vm_report.csv"
output_json_file = r"C:\Users\NaikVija\Scripts\vm_report.json"

# ---------------------------
# Load VM list
# ---------------------------
vm_df = pd.read_excel(vm_excel_file)
vm_names = [str(v).strip() for v in vm_df['VMName'].tolist()]
print(f"Loaded {len(vm_names)} VMs from Excel")

# ---------------------------
# Initialize Resource Graph Client
# ---------------------------
rg_client = ResourceGraphClient(credential)

# Query all VMs across all accessible subscriptions
query = """
Resources
| where type == "microsoft.compute/virtualmachines"
| project name, id, subscriptionId, resourceGroup, location
"""
request = QueryRequest(query=query, subscriptions=[], options={"top": 50000})
response = rg_client.resources(request)
all_vms = response.data

# Filter VMs by Excel list
matched_vms = [vm for vm in all_vms if vm['name'] in vm_names]
print(f"Found {len(matched_vms)} matching VMs across all subscriptions")

# ---------------------------
# Collect full VM inventory
# ---------------------------
vm_details = []

for vm in matched_vms:
    sub_id = vm['subscriptionId']
    rg = vm['resourceGroup']
    vm_name = vm['name']
    location = vm['location']

    compute_client = ComputeManagementClient(credential, sub_id)
    network_client = NetworkManagementClient(credential, sub_id)

    try:
        vm_info = compute_client.virtual_machines.get(rg, vm_name, expand='instanceView')
    except Exception as e:
        print(f"Failed to get VM {vm_name} in {sub_id}/{rg}: {e}")
        continue

    # ---------------------------
    # Safe attribute retrieval
    # ---------------------------
    # Power state
    power_state = None
    instance_view = getattr(vm_info, 'instance_view', None)
    if instance_view and getattr(instance_view, 'statuses', None):
        for status in instance_view.statuses:
            if getattr(status, 'code', '').startswith('PowerState/'):
                power_state = getattr(status, 'display_status', None)

    # OS details
    os_type = None
    os_name = None
    os_publisher = None
    storage_profile = getattr(vm_info, 'storage_profile', None)
    if storage_profile:
        os_disk = getattr(storage_profile, 'os_disk', None)
        if os_disk:
            os_type = getattr(os_disk, 'os_type', None)  # Already string
        image_ref = getattr(storage_profile, 'image_reference', None)
        if image_ref:
            os_name = getattr(image_ref, 'offer', None)
            os_publisher = getattr(image_ref, 'publisher', None)

    # VM size
    vm_size = getattr(getattr(vm_info, 'hardware_profile', None), 'vm_size', None)

    # NICs, IPs, NSGs
    nic_ids = []
    private_ips = []
    public_ips = []
    nsgs = []
    network_profile = getattr(vm_info, 'network_profile', None)
    if network_profile:
        for nic_ref in getattr(network_profile, 'network_interfaces', []):
            nic_id = getattr(nic_ref, 'id', None)
            if nic_id:
                nic_ids.append(nic_id)
                try:
                    nic_name = nic_id.split('/')[-1]
                    nic_rg = nic_id.split('/')[4]
                    nic_obj = network_client.network_interfaces.get(nic_rg, nic_name)

                    nsg_id = getattr(getattr(nic_obj, 'network_security_group', None), 'id', None)
                    nsgs.append(nsg_id)

                    for ip_config in getattr(nic_obj, 'ip_configurations', []):
                        private_ips.append(getattr(ip_config, 'private_ip_address', None))

                        pip_ref = getattr(ip_config, 'public_ip_address', None)
                        if pip_ref and getattr(pip_ref, 'id', None):
                            try:
                                pip_name = pip_ref.id.split('/')[-1]
                                pip_rg = pip_ref.id.split('/')[4]
                                pip_obj = network_client.public_ip_addresses.get(pip_rg, pip_name)
                                public_ips.append(getattr(pip_obj, 'ip_address', None))
                            except:
                                public_ips.append(None)
                except Exception as e:
                    print(f"Failed to get NIC {nic_id}: {e}")

    # Tags
    tags = getattr(vm_info, 'tags', None)

    # Append details
    vm_details.append({
        "VMName": vm_name,
        "SubscriptionId": sub_id,
        "ResourceGroup": rg,
        "Location": location,
        "PowerState": power_state,
        "OSType": os_type,
        "OSName": os_name,
        "OSPublisher": os_publisher,
        "VMSize": vm_size,
        "NICs": nic_ids,
        "PrivateIPs": private_ips,
        "PublicIPs": public_ips,
        "NSGs": nsgs,
        "Tags": tags
    })

# ---------------------------
# Save JSON + CSV
# ---------------------------
pd.DataFrame(vm_details).to_csv(output_csv_file, index=False)
with open(output_json_file, "w") as f:
    json.dump(vm_details, f, indent=4)

print(f"VM inventory report saved to {output_csv_file} and {output_json_file}")
