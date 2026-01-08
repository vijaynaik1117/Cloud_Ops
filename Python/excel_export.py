import csv
from collections import defaultdict

input_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\extension.csv"
output_file = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\agent_inventory.csv"

AMA_AGENTS = {
    "AzureMonitorLinuxAgent",
    "AzureMonitorWindowsAgent"
}

OMS_MMA_AGENTS = {
    "MicrosoftMonitoringAgent",
    "OmsAgentForLinux"
}

vm_data = defaultdict(lambda: {
    "subscription": "",
    "resource_group": "",
    "ama": False,
    "oms": False
})

# -------- Read input CSV --------
with open(input_file, newline="", encoding="utf-8") as f:
    reader = csv.DictReader(f)
    for row in reader:
        vm_name = row.get("VMName", "").strip()
        agent_type = row.get("Type", "").strip()

        if not vm_name:
            continue

        vm_data[vm_name]["subscription"] = row.get("SubscriptionId", "")
        vm_data[vm_name]["resource_group"] = row.get("ResourceGroup", "")

        if agent_type in AMA_AGENTS:
            vm_data[vm_name]["ama"] = True

        if agent_type in OMS_MMA_AGENTS:
            vm_data[vm_name]["oms"] = True

# -------- Write output CSV --------
with open(output_file, "w", newline="", encoding="utf-8") as f:
    fieldnames = [
        "VM NAME",
        "SUBSCRIPTION",
        "RESOURCE GROUP",
        "AMA agent",
        "OMS/MMA agent",
        "Agent"
    ]

    writer = csv.DictWriter(f, fieldnames=fieldnames)
    writer.writeheader()

    for vm, data in vm_data.items():
        ama = "Yes" if data["ama"] else "No"
        oms = "Yes" if data["oms"] else "No"
        agent = "Yes" if (data["ama"] or data["oms"]) else "No"

        writer.writerow({
            "VM NAME": vm,
            "SUBSCRIPTION": data["subscription"],
            "RESOURCE GROUP": data["resource_group"],
            "AMA agent": ama,
            "OMS/MMA agent": oms,
            "Agent": agent
        })

print(f"Agent inventory generated: {output_file}")
