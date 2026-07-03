"""
Azure Update Manager - Bulk Patch Orchestration Mode Updater
Reads VM list from Excel (VMName, SubscriptionName, ResourceGroup)
and sets PatchMode + AssessmentMode to AutomaticByPlatform.

Requirements:
    pip install azure-identity azure-mgmt-compute openpyxl pandas

Excel columns expected:
    VMName | SubscriptionName | ResourceGroup
"""

import pandas as pd
from azure.identity import AzureCliCredential, DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.resource import SubscriptionClient
import sys
import time

EXCEL_FILE = "vm_list.xlsx"  # <-- update path to your xlsx file
PATCH_MODE = "AutomaticByPlatform"
ASSESSMENT_MODE = "AutomaticByPlatform"


def get_subscription_id_map(credential):
    """Build a map of SubscriptionName -> SubscriptionId."""
    sub_client = SubscriptionClient(credential)
    return {sub.display_name: sub.subscription_id for sub in sub_client.subscriptions.list()}


def update_vm_patch_mode(compute_client, resource_group, vm_name):
    """Update patch orchestration and assessment mode for a single VM."""
    vm = compute_client.virtual_machines.get(resource_group, vm_name)
    os_type = vm.storage_profile.os_disk.os_type  # 'Windows' or 'Linux'

    if os_type == "Windows":
        patch_settings = vm.os_profile.windows_configuration.patch_settings
        patch_settings.patch_mode = PATCH_MODE
        patch_settings.assessment_mode = ASSESSMENT_MODE
    elif os_type == "Linux":
        patch_settings = vm.os_profile.linux_configuration.patch_settings
        patch_settings.patch_mode = PATCH_MODE
        patch_settings.assessment_mode = ASSESSMENT_MODE
    else:
        raise ValueError(f"Unknown OS type: {os_type}")

    poller = compute_client.virtual_machines.begin_create_or_update(
        resource_group, vm_name, vm
    )
    poller.result()  # Wait for completion
    return os_type


def main():
    # Load Excel
    try:
        df = pd.read_excel(EXCEL_FILE)
    except FileNotFoundError:
        print(f"ERROR: Excel file not found: {EXCEL_FILE}")
        sys.exit(1)

    # Normalize column names
    df.columns = df.columns.str.strip()
    required_cols = {"VMName", "SubscriptionName", "ResourceGroup"}
    if not required_cols.issubset(df.columns):
        print(f"ERROR: Excel must have columns: {required_cols}")
        print(f"Found: {list(df.columns)}")
        sys.exit(1)

    # Authenticate
    print("Authenticating with Azure...")
    try:
        credential = AzureCliCredential()  # Uses 'az login' session
    except Exception:
        credential = DefaultAzureCredential()

    # Get subscription name -> ID mapping
    print("Fetching subscriptions...")
    try:
        sub_map = get_subscription_id_map(credential)
    except Exception as e:
        print(f"ERROR fetching subscriptions: {e}")
        sys.exit(1)

    results = []

    for _, row in df.iterrows():
        vm_name = str(row["VMName"]).strip()
        sub_name = str(row["SubscriptionName"]).strip()
        rg = str(row["ResourceGroup"]).strip()

        print(f"\n{'='*60}")
        print(f"VM: {vm_name} | Subscription: {sub_name} | RG: {rg}")

        # Resolve subscription ID
        sub_id = sub_map.get(sub_name)
        if not sub_id:
            msg = f"Subscription '{sub_name}' not found or no access."
            print(f"  SKIP: {msg}")
            results.append({"VMName": vm_name, "Subscription": sub_name, "ResourceGroup": rg, "Status": "SKIPPED", "Detail": msg})
            continue

        try:
            compute_client = ComputeManagementClient(credential, sub_id)
            os_type = update_vm_patch_mode(compute_client, rg, vm_name)
            msg = f"Updated successfully ({os_type})"
            print(f"  SUCCESS: {msg}")
            results.append({"VMName": vm_name, "Subscription": sub_name, "ResourceGroup": rg, "Status": "SUCCESS", "Detail": msg})

        except Exception as e:
            msg = str(e)
            print(f"  FAILED: {msg}")
            results.append({"VMName": vm_name, "Subscription": sub_name, "ResourceGroup": rg, "Status": "FAILED", "Detail": msg})

        time.sleep(1)  # Avoid throttling

    # Summary
    print(f"\n{'='*60}")
    print("SUMMARY")
    print(f"{'='*60}")
    results_df = pd.DataFrame(results)
    print(results_df[["VMName", "Subscription", "Status"]].to_string(index=False))

    # Save results to Excel
    output_file = "patch_update_results.xlsx"
    results_df.to_excel(output_file, index=False)
    print(f"\nDetailed results saved to: {output_file}")

    total = len(results)
    success = sum(1 for r in results if r["Status"] == "SUCCESS")
    failed = sum(1 for r in results if r["Status"] == "FAILED")
    skipped = sum(1 for r in results if r["Status"] == "SKIPPED")
    print(f"\nTotal: {total} | Success: {success} | Failed: {failed} | Skipped: {skipped}")


if __name__ == "__main__":
    main()
