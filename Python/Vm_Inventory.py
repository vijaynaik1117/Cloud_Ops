import os
import json
import pandas as pd
from azure.identity import DeviceCodeCredential
from azure.mgmt.resourcegraph import ResourceGraphClient
from azure.mgmt.resourcegraph.models import QueryRequest
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.network import NetworkManagementClient

# ---------------------------
# Authentication via Device Login
# ---------------------------
print("Authenticating via Device Login...")
credential = DeviceCodeCredential()

# ---------------------------
# Input / Output files
# ---------------------------
vm_excel_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_list.xlsx"
output_csv_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_report.csv"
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
        print(f"Failed to get VM {vm_name}: {e}")
        continue

    # ---------------------------
    # Power State
    # ---------------------------
    power_state = None
    instance_view = getattr(vm_info, "instance_view", None)
    if instance_view and getattr(instance_view, "statuses", None):
        for status in instance_view.statuses:
            code = getattr(status, "code", "")
            if code.startswith("PowerState/"):
                power_state = getattr(status, "display_status", None)

    # ---------------------------
    # OS Info
    # ---------------------------
    storage_profile = getattr(vm_info, 'storage_profile', None)
    os_type = None
    os_name = None
    os_publisher = None
    if storage_profile:
        os_disk = getattr(storage_profile, "os_disk", None)
        if os_disk:
            os_type = getattr(os_disk, "os_type", None)
        image_ref = getattr(storage_profile, "image_reference", None)
        if image_ref:
            os_name = getattr(image_ref, "offer", None)
            os_publisher = getattr(image_ref, "publisher", None)

    # ---------------------------
    # VM Size
    # ---------------------------
    vm_size = getattr(getattr(vm_info, "hardware_profile", None), "vm_size", None)

    # ---------------------------
    # Host Encryption
    # ---------------------------
    host_encryption = None
    try:
        if hasattr(vm_info.security_profile, "encryption_at_host"):
            host_encryption = vm_info.security_profile.encryption_at_host
        else:
            host_encryption = "Not Supported / Not Available"
    except:
        host_encryption = "Not Available"

    # ---------------------------
    # NICs, IPs, NSGs, NSG Rules
    # ---------------------------
    nic_ids = []
    private_ips = []
    public_ips = []
    nsgs = []
    nsg_rules = []

    network_profile = getattr(vm_info, "network_profile", None)
    if network_profile:
        for nic_ref in getattr(network_profile, "network_interfaces", []):
            nic_id = getattr(nic_ref, "id", None)
            if not nic_id:
                continue
            nic_ids.append(nic_id)
            try:
                nic_name = nic_id.split("/")[-1]
                nic_rg = nic_id.split("/")[4]
                nic_obj = network_client.network_interfaces.get(nic_rg, nic_name)

                # NSG
                nsg_obj = getattr(nic_obj, "network_security_group", None)
                nsg_id = getattr(nsg_obj, "id", None)
                nsgs.append(nsg_id)

                # NSG rules
                rules = []
                if nsg_obj:
                    nsg_name = nsg_id.split("/")[-1]
                    nsg_rg = nsg_id.split("/")[4]
                    try:
                        nsg_full = network_client.network_security_groups.get(nsg_rg, nsg_name)
                        for rule in getattr(nsg_full, "security_rules", []):
                            rules.append({
                                "Name": rule.name,
                                "Priority": rule.priority,
                                "Direction": rule.direction,
                                "Access": rule.access,
                                "Protocol": rule.protocol,
                                "Source": rule.source_address_prefix,
                                "Destination": rule.destination_address_prefix,
                                "SourcePort": rule.source_port_range,
                                "DestinationPort": rule.destination_port_range
                            })
                    except:
                        rules = []
                nsg_rules.append(rules)

                # IP configurations
                for ipconf in getattr(nic_obj, "ip_configurations", []):
                    private_ips.append(getattr(ipconf, "private_ip_address", None))
                    pip_ref = getattr(ipconf, "public_ip_address", None)
                    if pip_ref and getattr(pip_ref, "id", None):
                        try:
                            pip_name = pip_ref.id.split("/")[-1]
                            pip_rg = pip_ref.id.split("/")[4]
                            pip_obj = network_client.public_ip_addresses.get(pip_rg, pip_name)
                            public_ips.append(getattr(pip_obj, "ip_address", None))
                        except:
                            public_ips.append(None)
            except Exception as e:
                print(f"Failed NIC lookup {nic_id}: {e}")

    # ---------------------------
    # Extensions installed
    # ---------------------------
    extensions = []
    try:
        for ext in compute_client.virtual_machine_extensions.list(rg, vm_name):
            extensions.append({
                "Name": ext.name,
                "Publisher": ext.publisher,
                "Type": ext.virtual_machine_extension_type,
                "ProvisioningState": ext.provisioning_state
            })
    except:
        extensions = []

    # ---------------------------
    # Disks info
    # ---------------------------
    disks = []
    if storage_profile:
        for disk_ref in getattr(storage_profile, 'data_disks', []):
            disks.append({
                "Name": disk_ref.name,
                "SizeGB": disk_ref.disk_size_gb,
                "Lun": disk_ref.lun,
                "Caching": disk_ref.caching,
                "ManagedDiskType": getattr(disk_ref.managed_disk, "storage_account_type", None)
            })
        # OS disk
        os_disk_info = getattr(storage_profile, 'os_disk', None)
        if os_disk_info:
            disks.append({
                "Name": os_disk_info.name,
                "SizeGB": os_disk_info.disk_size_gb,
                "Lun": "OS",
                "Caching": os_disk_info.caching,
                "ManagedDiskType": getattr(os_disk_info.managed_disk, "storage_account_type", None)
            })

    # ---------------------------
    # Backup status (placeholder)
    # ---------------------------
    backup_status = "Not Implemented"

    # ---------------------------
    # Defender status (placeholder)
    # ---------------------------
    defender_status = "Not Implemented"

    # ---------------------------
    # Append VM Details
    # ---------------------------
    vm_details.append({
        "VMName": vm_name,
        "SubscriptionId": sub_id,
        "ResourceGroup": rg,
        "Location": location,
        "VMSize": vm_size,
        "PowerState": power_state,
        "OSType": os_type,
        "OSName": os_name,
        "OSPublisher": os_publisher,
        "HostEncryptionEnabled": host_encryption,
        "NICs": nic_ids,
        "PrivateIPs": private_ips,
        "PublicIPs": public_ips,
        "NSGs": nsgs,
        "NSGRules": nsg_rules,
        "Extensions": extensions,
        "Disks": disks,
        "BackupStatus": backup_status,
        "DefenderStatus": defender_status,
        "Tags": getattr(vm_info, "tags", None)
    })

# ---------------------------
# Save CSV & JSON
# ---------------------------
pd.DataFrame(vm_details).to_csv(output_csv_file, index=False)
with open(output_json_file, "w") as f:
    json.dump(vm_details, f, indent=4)

print("\nVM inventory report saved:")
print(f" → CSV  : {output_csv_file}")
print(f" → JSON : {output_json_file}")
