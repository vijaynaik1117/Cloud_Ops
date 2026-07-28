#!/usr/bin/env python3
"""
vm_status_report.py

Python equivalent of the PowerShell "VM_Status_Report" script, with parallel
execution across configurable worker threads.

Reads an Excel file with columns: VMName, SubscriptionName, ResourceGroup.
(Subscription NAME, not ID - the script resolves each name to its
subscription ID once at startup by listing subscriptions your account can
see, then reuses that mapping for every VM lookup.)

For each row (in parallel), checks whether the VM exists in that
subscription/resource group and, if so, its current power state. Writes the
combined results to an output Excel file.

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-subscription pandas openpyxl

Auth:
    Uses DefaultAzureCredential, which picks up an existing `az login`
    session automatically (equivalent to Connect-AzAccount in the PS
    version). Run `az login` first if you haven't already, and make sure
    your account has read access on every subscription in the input file.

Usage:
    python vm_status_report.py --input vm_list.xlsx --output VM_Status_Report.xlsx
    python vm_status_report.py --input vm_list.xlsx --workers 20   # more parallelism
"""

import argparse
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.subscription import SubscriptionClient

_print_lock = threading.Lock()

RESULT_COLUMNS = ["SubscriptionName", "SubscriptionId", "ResourceGroup", "VMName", "FoundInPortal", "PowerState"]


def log(msg: str) -> None:
    """Thread-safe print (workers log concurrently)."""
    with _print_lock:
        print(msg, flush=True)


def build_subscription_name_map(credential) -> dict:
    """
    List every subscription visible to the signed-in account and build a
    {display_name: subscription_id} map. Done once upfront so worker threads
    don't each re-list subscriptions.
    """
    sub_client = SubscriptionClient(credential)
    name_map = {}
    for sub in sub_client.subscriptions.list():
        name_map[sub.display_name] = sub.subscription_id
    return name_map


def check_vm(credential, subscription_name: str, subscription_id: str, rg_name: str, vm_name: str, index: int, total: int) -> dict:
    """Look up a single VM and its power state. Runs inside a worker thread."""
    if subscription_id is None:
        log(f"[{index}/{total}] '{vm_name}' -> Subscription '{subscription_name}' not found or not accessible")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": "",
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "FoundInPortal": "No",
            "PowerState": "Subscription not found or not accessible",
        }

    log(f"[{index}/{total}] Checking VM '{vm_name}' (sub='{subscription_name}', rg={rg_name})...")

    try:
        client = ComputeManagementClient(credential, subscription_id)
        # expand="instanceView" gets existence + power state in a single call
        # (equivalent of the PS script's two separate Get-AzVM calls).
        vm = client.virtual_machines.get(rg_name, vm_name, expand="instanceView")

        power_state = "Unknown"
        for status in (vm.instance_view.statuses or []) if vm.instance_view else []:
            if status.code and status.code.startswith("PowerState/"):
                power_state = status.display_status
                break

        log(f"[{index}/{total}] '{vm_name}' -> Found, {power_state}")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "FoundInPortal": "Yes",
            "PowerState": power_state,
        }

    except ResourceNotFoundError:
        log(f"[{index}/{total}] '{vm_name}' -> Not Found")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "FoundInPortal": "No",
            "PowerState": "Not Found",
        }
    except HttpResponseError as e:
        log(f"[{index}/{total}] '{vm_name}' -> Error: {e.message or e}")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "FoundInPortal": "No",
            "PowerState": f"Error: {e.message or e}",
        }
    except Exception as e:
        log(f"[{index}/{total}] '{vm_name}' -> Error: {e}")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "FoundInPortal": "No",
            "PowerState": f"Error: {e}",
        }


def autosize_columns(path: str) -> None:
    """Best-effort column auto-sizing, equivalent of Export-Excel -AutoSize."""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    ws = wb.active
    for col_cells in ws.columns:
        length = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = length + 2
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Check VM existence/power state across subscriptions, in parallel.")
    parser.add_argument("--input", default="vm_list.xlsx", help="Input Excel file (columns: VMName, SubscriptionName, ResourceGroup)")
    parser.add_argument("--output", default="VM_Status_Report.xlsx", help="Output Excel report path")
    parser.add_argument("--workers", type=int, default=8, help="Number of parallel worker threads (default: 8)")
    args = parser.parse_args()

    try:
        df = pd.read_excel(args.input, engine="openpyxl")
    except Exception as e:
        sys.exit(f"ERROR: Failed to read '{args.input}': {e}")

    required_cols = {"VMName", "SubscriptionName", "ResourceGroup"}
    missing = required_cols - set(df.columns)
    if missing:
        sys.exit(f"ERROR: Input file is missing required column(s): {', '.join(sorted(missing))}")

    if df.empty:
        sys.exit("WARNING: No records found in input file.")

    rows = df.to_dict("records")
    total = len(rows)

    log("Authenticating to Azure (DefaultAzureCredential - reuses your cached `az login` session)...")
    credential = DefaultAzureCredential()

    log("Resolving subscription names to subscription IDs...")
    name_to_id = build_subscription_name_map(credential)
    unresolved = {str(r["SubscriptionName"]).strip() for r in rows} - set(name_to_id)
    if unresolved:
        log(f"WARNING: These subscription name(s) were not found / not accessible: {', '.join(sorted(unresolved))}")

    log(f"Processing {total} VM(s) with {args.workers} parallel worker(s)...")
    results = [None] * total
    with ThreadPoolExecutor(max_workers=args.workers) as executor:
        future_to_index = {
            executor.submit(
                check_vm,
                credential,
                str(row["SubscriptionName"]).strip(),
                name_to_id.get(str(row["SubscriptionName"]).strip()),
                str(row["ResourceGroup"]).strip(),
                str(row["VMName"]).strip(),
                i + 1,
                total,
            ): i
            for i, row in enumerate(rows)
        }
        for future in as_completed(future_to_index):
            i = future_to_index[future]
            results[i] = future.result()

    out_df = pd.DataFrame(results, columns=RESULT_COLUMNS)

    try:
        out_df.to_excel(args.output, index=False, engine="openpyxl")
        autosize_columns(args.output)
    except Exception as e:
        sys.exit(f"ERROR: Failed to write output file '{args.output}': {e}")

    found = sum(1 for r in results if r["FoundInPortal"] == "Yes")
    log(f"\nDone. {found}/{total} VMs found. Report written to: {args.output}")


if __name__ == "__main__":
    main()