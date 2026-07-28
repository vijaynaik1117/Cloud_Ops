#!/usr/bin/env python3
"""
vm_power_control.py

Bulk start / stop Azure VMs in parallel, driven by the same vm_list.xlsx
used by vm_status_report.py (columns: VMName, SubscriptionName,
ResourceGroup).

"stop" here means DEALLOCATE: it releases the underlying hardware (the VM
shows "Deallocated" in the portal) so you stop being billed for compute
(disks are still billed). This is exactly what happens when you click
"Stop" in the Azure Portal. It is NOT a power-off-but-still-allocated
operation, which would leave you paying for compute.

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-subscription pandas openpyxl

Auth:
    Uses DefaultAzureCredential, which reuses your cached `az login`
    session. Run `az login` first if you haven't already, and make sure
    your account has Contributor (or VM Contributor) rights on every
    subscription/resource group in the input file.

Usage:
    # Preview only - no changes made, just shows what would happen:
    python vm_power_control.py --input vm_list.xlsx --action stop --dry-run

    # Actually stop (deallocate) every VM in the file, 10 at a time:
    python vm_power_control.py --input vm_list.xlsx --action stop --workers 10

    # Start every VM in the file:
    python vm_power_control.py --input vm_list.xlsx --action start

    # Skip the interactive confirmation prompt (e.g. for scheduled runs):
    python vm_power_control.py --input vm_list.xlsx --action start --yes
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

RESULT_COLUMNS = ["SubscriptionName", "SubscriptionId", "ResourceGroup", "VMName", "Action", "Result", "Message"]


def log(msg: str) -> None:
    """Thread-safe print (workers log concurrently)."""
    with _print_lock:
        print(msg, flush=True)


def build_subscription_name_map(credential) -> dict:
    """{display_name: subscription_id} for every subscription the account can see."""
    sub_client = SubscriptionClient(credential)
    return {s.display_name: s.subscription_id for s in sub_client.subscriptions.list()}


def apply_action(
    credential,
    action: str,
    subscription_name: str,
    subscription_id: str,
    rg_name: str,
    vm_name: str,
    index: int,
    total: int,
    dry_run: bool,
) -> dict:
    """Start or deallocate a single VM. Runs inside a worker thread."""
    label = "Deallocate (stop)" if action == "stop" else "Start"

    if subscription_id is None:
        log(f"[{index}/{total}] '{vm_name}' -> subscription '{subscription_name}' not found/accessible")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": "",
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Failed",
            "Message": "Subscription not found or not accessible",
        }

    if dry_run:
        log(f"[{index}/{total}] DRY-RUN: would {label} '{vm_name}' (sub='{subscription_name}', rg={rg_name})")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Dry-run",
            "Message": f"Would {label.lower()}",
        }

    log(f"[{index}/{total}] {label} '{vm_name}' (sub='{subscription_name}', rg={rg_name})...")
    try:
        client = ComputeManagementClient(credential, subscription_id)
        if action == "start":
            poller = client.virtual_machines.begin_start(rg_name, vm_name)
        else:
            poller = client.virtual_machines.begin_deallocate(rg_name, vm_name)
        poller.result()  # block until the long-running operation completes

        log(f"[{index}/{total}] '{vm_name}' -> {label} succeeded")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Success",
            "Message": "",
        }
    except ResourceNotFoundError:
        log(f"[{index}/{total}] '{vm_name}' -> Not Found")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Failed",
            "Message": "VM not found",
        }
    except HttpResponseError as e:
        log(f"[{index}/{total}] '{vm_name}' -> Error: {e.message or e}")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Failed",
            "Message": str(e.message or e),
        }
    except Exception as e:
        log(f"[{index}/{total}] '{vm_name}' -> Error: {e}")
        return {
            "SubscriptionName": subscription_name,
            "SubscriptionId": subscription_id,
            "ResourceGroup": rg_name,
            "VMName": vm_name,
            "Action": action,
            "Result": "Failed",
            "Message": str(e),
        }


def autosize_columns(path: str) -> None:
    """Best-effort column auto-sizing."""
    from openpyxl import load_workbook

    wb = load_workbook(path)
    ws = wb.active
    for col_cells in ws.columns:
        length = max((len(str(c.value)) if c.value is not None else 0) for c in col_cells)
        ws.column_dimensions[col_cells[0].column_letter].width = length + 2
    wb.save(path)


def main():
    parser = argparse.ArgumentParser(description="Bulk start/stop (deallocate) Azure VMs in parallel from an Excel list.")
    parser.add_argument("--input", default="vm_list.xlsx", help="Input Excel file (columns: VMName, SubscriptionName, ResourceGroup)")
    parser.add_argument("--output", default="VM_Power_Action_Report.xlsx", help="Output Excel report path")
    parser.add_argument("--action", required=True, choices=["start", "stop"], help="'start' powers VMs on, 'stop' deallocates them")
    parser.add_argument("--workers", type=int, default=8, help="Number of parallel worker threads (default: 8)")
    parser.add_argument("--dry-run", action="store_true", help="Preview what would happen without changing anything")
    parser.add_argument("--yes", action="store_true", help="Skip the confirmation prompt (needed for non-interactive/scheduled runs)")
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

    label = "START" if args.action == "start" else "STOP (deallocate)"
    log(f"About to {label} {total} VM(s) from '{args.input}':")
    for r in rows:
        log(f"  - {r['VMName']}  (sub='{r['SubscriptionName']}', rg={r['ResourceGroup']})")

    if not args.dry_run and not args.yes:
        confirm = input(f"\nType 'yes' to {label} these {total} VM(s): ").strip().lower()
        if confirm != "yes":
            sys.exit("Aborted - no changes made.")

    log("\nAuthenticating to Azure (DefaultAzureCredential - reuses your cached `az login` session)...")
    credential = DefaultAzureCredential()

    log("Resolving subscription names to subscription IDs...")
    name_to_id = build_subscription_name_map(credential)
    unresolved = {str(r["SubscriptionName"]).strip() for r in rows} - set(name_to_id)
    if unresolved:
        log(f"WARNING: These subscription name(s) were not found / not accessible: {', '.join(sorted(unresolved))}")

    log(f"Processing {total} VM(s) with {args.workers} parallel worker(s)...\n")
    results = [None] * total
    with ThreadPoolExecutor(max_workers=args.workers) as executor:
        future_to_index = {
            executor.submit(
                apply_action,
                credential,
                args.action,
                str(row["SubscriptionName"]).strip(),
                name_to_id.get(str(row["SubscriptionName"]).strip()),
                str(row["ResourceGroup"]).strip(),
                str(row["VMName"]).strip(),
                i + 1,
                total,
                args.dry_run,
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

    succeeded = sum(1 for r in results if r["Result"] == "Success")
    log(f"\nDone. {succeeded}/{total} succeeded. Report written to: {args.output}")


if __name__ == "__main__":
    main()
