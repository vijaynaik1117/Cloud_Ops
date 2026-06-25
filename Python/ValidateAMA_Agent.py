import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.resource.subscriptions import SubscriptionClient

# =========================================================
# CONFIGURATION
# =========================================================

INPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\vm_list.xlsx"

CSV_REPORT = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\AMA_Installation_Report.csv"

EXCEL_REPORT = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\AMA_Installation_Report.xlsx"

# ---------------------------------------------------------
# True  = Validation Only
# False = Install AMA if missing
# ---------------------------------------------------------

DRY_RUN = True

# =========================================================
# AZURE AUTHENTICATION
# =========================================================

credential = DefaultAzureCredential()

# =========================================================
# LOAD ALL SUBSCRIPTIONS
# =========================================================

print("Loading Azure subscriptions...")

subscription_client = SubscriptionClient(credential)

subscription_map = {}

for sub in subscription_client.subscriptions.list():

    subscription_map[sub.display_name.lower()] = sub.subscription_id
    subscription_map[sub.subscription_id.lower()] = sub.subscription_id

print(f"Loaded {len(subscription_map)} subscriptions")

# =========================================================
# READ INPUT FILE
# =========================================================

df = pd.read_excel(INPUT_FILE)

results = []

# =========================================================
# PROCESS EACH VM
# =========================================================

for _, row in df.iterrows():

    vm_name = str(row["VMName"]).strip()
    subscription_input = str(row["SubscriptionName"]).strip()
    resource_group = str(row["ResourceGroup"]).strip()

    print("\n===================================================")
    print(f"Checking VM: {vm_name}")

    result = {
        "VMName": vm_name,
        "SubscriptionName": subscription_input,
        "ResourceGroup": resource_group,
        "OperatingSystem": "",
        "AMAInstalled": "",
        "AMAExtension": "",
        "CurrentVersion": "",
        "AvailableVersion": "Latest",
        "ExtensionProvisioningState": "",
        "ActionTaken": "",
        "RebootRequired": "No",
        "Status": "",
        "Message": ""
    }

    try:

        # =================================================
        # RESOLVE SUBSCRIPTION
        # =================================================

        sub_key = subscription_input.lower()

        if sub_key not in subscription_map:

            result["Status"] = "Failed"
            result["Message"] = "Subscription not found"

            results.append(result)
            continue

        subscription_id = subscription_map[sub_key]

        print(f"Subscription ID: {subscription_id}")

        # =================================================
        # CREATE COMPUTE CLIENT
        # =================================================

        compute_client = ComputeManagementClient(
            credential,
            subscription_id
        )

        # =================================================
        # GET VM DETAILS
        # =================================================

        vm = compute_client.virtual_machines.get(
            resource_group,
            vm_name
        )

        # =================================================
        # GET OS TYPE
        # =================================================

        os_disk = vm.storage_profile.os_disk.os_type

        if hasattr(os_disk, "value"):
            os_type = os_disk.value
        else:
            os_type = str(os_disk)

        os_type = os_type.strip()

        result["OperatingSystem"] = os_type

        print(f"OS Type: {os_type}")

        # =================================================
        # GET VM EXTENSIONS
        # =================================================

        extensions_result = compute_client.virtual_machine_extensions.list(
            resource_group,
            vm_name
        )

        extensions = extensions_result.value

        extension_names = [ext.name for ext in extensions]

        print(f"Extensions Found: {extension_names}")

        # =================================================
        # DETERMINE AMA EXTENSION TYPE
        # =================================================

        if os_type.lower() == "windows":

            ama_extension_name = "AzureMonitorWindowsAgent"

        else:

            ama_extension_name = "AzureMonitorLinuxAgent"

        result["AMAExtension"] = ama_extension_name

        # =================================================
        # CHECK IF AMA EXISTS
        # =================================================

        ama_installed = False
        current_version = ""
        provisioning_state = ""

        for ext in extensions:

            extension_type = ""

            if hasattr(ext, "type_properties_type"):
                extension_type = str(ext.type_properties_type)

            elif hasattr(ext, "type"):
                extension_type = str(ext.type)

            if extension_type.lower() == ama_extension_name.lower():

                ama_installed = True

                if hasattr(ext, "type_handler_version"):
                    current_version = str(ext.type_handler_version)

                if hasattr(ext, "provisioning_state"):
                    provisioning_state = str(ext.provisioning_state)

                break

        result["CurrentVersion"] = current_version
        result["ExtensionProvisioningState"] = provisioning_state

        # =================================================
        # AMA ALREADY INSTALLED
        # =================================================

        if ama_installed:

            print("AMA already installed")

            result["AMAInstalled"] = "Yes"
            result["ActionTaken"] = "No Action Required"
            result["Status"] = "Success"
            result["Message"] = "AMA already installed"

            results.append(result)
            continue

        # =================================================
        # AMA NOT INSTALLED
        # =================================================

        print("AMA NOT installed")

        result["AMAInstalled"] = "No"
        result["CurrentVersion"] = "Not Installed"
        result["ExtensionProvisioningState"] = "Not Installed"

        # =================================================
        # DRY RUN MODE
        # =================================================

        if DRY_RUN:

            result["ActionTaken"] = f"Dry Run - Would Install {ama_extension_name}"
            result["Status"] = "Preview"
            result["Message"] = "No changes made"

            results.append(result)
            continue

        # =================================================
        # INSTALL AMA EXTENSION
        # =================================================

        print(f"Installing {ama_extension_name}")

        extension_parameters = {
            "location": vm.location,
            "publisher": "Microsoft.Azure.Monitor",
            "type_properties_type": ama_extension_name,
            "type_handler_version": "1.0",
            "auto_upgrade_minor_version": True,
            "enable_automatic_upgrade": True,
            "settings": {}
        }

        install = compute_client.virtual_machine_extensions.begin_create_or_update(
            resource_group_name=resource_group,
            vm_name=vm_name,
            vm_extension_name=ama_extension_name,
            extension_parameters=extension_parameters
        )

        install.result()

        print("AMA installed successfully")

        # =================================================
        # IMPORTANT:
        # AMA INSTALLATION DOES NOT REBOOT VM
        # =================================================

        result["AMAInstalled"] = "Yes"
        result["CurrentVersion"] = "1.0"
        result["ExtensionProvisioningState"] = "Succeeded"
        result["ActionTaken"] = f"Installed {ama_extension_name}"
        result["RebootRequired"] = "No"
        result["Status"] = "Success"
        result["Message"] = "AMA installed successfully without reboot"

    except Exception as e:

        print(f"ERROR: {e}")

        result["Status"] = "Failed"
        result["Message"] = str(e)

    results.append(result)

# =========================================================
# EXPORT REPORTS
# =========================================================

report_df = pd.DataFrame(results)

report_df.to_csv(CSV_REPORT, index=False)

report_df.to_excel(EXCEL_REPORT, index=False)

# =========================================================
# COMPLETED
# =========================================================

print("\n===================================================")
print("AMA VALIDATION / INSTALLATION COMPLETED")
print(f"CSV Report   : {CSV_REPORT}")
print(f"Excel Report : {EXCEL_REPORT}")
print("NO VM REBOOT PERFORMED")
print("===================================================")