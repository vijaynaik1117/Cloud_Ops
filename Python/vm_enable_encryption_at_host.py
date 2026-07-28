#!/usr/bin/env python3
"""
vm_enable_encryption_at_host.py

Enables "Encryption at host" on existing Azure VMs in parallel, driven by
the same vm_list.xlsx used by the other scripts (columns: VMName,
SubscriptionName, ResourceGroup).

For each VM this reproduces the portal procedure exactly:
    1. Deallocate the VM (required - the setting can't change on a running VM).
    2. Set Encryption at host = Yes  (VM's Disks -> Additional settings -> Save).
    3. Start the VM again.
    4. Verify - read the VM back and confirm Encryption at host is now Enabled.

No pre-checks are done for VM size support or prior Azure Disk Encryption
use - the script just attempts the change. If Azure rejects it for either
of those reasons (or any other), the row is marked "Failed" with whatever
error message Azure returns, unmodified - no extra interpretation added.

The VM is always restarted at the end (even if the encryption update
failed) so a failed attempt doesn't leave it sitting deallocated.

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-subscription pandas openpyxl

Auth:
    Uses DefaultAzureCredential (reuses your cached `az login` session).

Usage:
    # Preview only - no changes made:
    python vm_enable_encryption_at_host.py --input vm_list.xlsx --dry-run

    # Actually run, 10 VMs at a time:
    python vm_enable_encryption_at_host.py --input vm_list.xlsx --workers 10

    # Skip the interactive confirmation prompt (e.g. scheduled runs):
    python vm_enable_encryption_at_host.py --input vm_list.xlsx --yes
"""

import argparse
import sys
import threading
from concurrent.futures import ThreadPoolExecutor, as_completed

import pandas as pd
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.subscription import SubscriptionClient

_print_lock = threading.Lock()

RESULT_COLUMNS = [
    "SubscriptionName", "SubscriptionId", "ResourceGroup", "VMName",
    "Result", "EncryptionAtHostVerified", "Message",
]


def log(msg: str) -> None:
    """Thread-safe print (workers log concurrently)."""
    with _print_lock:
        print(msg, flush=True)


def build_subscription_name_map(credential) -> dict:
    """{display_name: subscription_id} for every subscription the account can see."""
    sub_client = SubscriptionClient(credential)
    return {s.display_name: s.subscription_id for s in sub_client.subscriptions.list()}


def enable_encryption_at_host(
    credential,
    subscription_name: str,
    subscription_id: str,
    rg_name: str,
    vm_name: str,
    index: int,
    total: int,
    dry_run: bool,
) -> dict:
    """Run the full deallocate -> enable -> start -> verify sequence for one VM."""
    base = {
        "SubscriptionName": subscription_name,
        "SubscriptionId": subscription_id or "",
        "ResourceGroup": rg_name,
        "VMName": vm_name,
    }

    if subscription_id is None:
        log(f"[{index}/{total}] '{vm_name}' -> subscription '{subscription_name}' not found/accessible")
        return {**base, "Result": "Failed", "EncryptionAtHostVerified": "", "Message": "Subscription not found or not accessible"}

    if dry_run:
        log(f"[{index}/{total}] DRY-RUN: would deallocate, enable Encryption at host, and restart '{vm_name}' (sub='{subscription_name}', rg={rg_name})")
        return {**base, "Result": "Dry-run", "EncryptionAtHostVerified": "", "Message": "Would enable Encryption at host"}

    client = ComputeManagementClient(credential, subscription_id)
    deallocated = False

    try:
        log(f"[{index}/{total}] '{vm_name}' -> deallocating...")
        client.virtual_machines.begin_deallocate(rg_name, vm_name).result()
        deallocated = True

        log(f"[{index}/{total}] '{vm_name}' -> setting Encryption at host = Yes...")
        client.virtual_machines.begin_update(
            rg_name, vm_name, {"security_profile": {"encryption_at_host": True}}
        ).result()

        log(f"[{index}/{total}] '{vm_name}' -> update succeeded, verifying...")
        vm = client.virtual_machines.get(rg_name, vm_name)
        verified = bool(vm.security_profile and vm.security_profile.encryption_at_host)

        result = "Success" if verified else "Failed"
        message = "" if verified else "Update call succeeded but Encryption at host did not read back as enabled"
        log(f"[{index}/{total}] '{vm_name}' -> {result} (verified={verified})")

    except Exception as e:
        result = "Failed"
        verified = False
        message = str(e)
        log(f"[{index}/{total}] '{vm_name}' -> Failed: {message}")

    finally:
        # Always try to bring the VM back up, whether or not the change succeeded.
        try:
            if deallocated:
                log(f"[{index}/{total}] '{vm_name}' -> starting...")
                client.virtual_machines.begin_start(rg_name, vm_name).result()
                log(f"[{index}/{total}] '{vm_name}' -> started")
        except Exception as start_err:
            log(f"[{index}/{total}] '{vm_name}' -> WARNING: failed to restart VM: {start_err}")
            if result == "Success":
                message = f"Encryption enabled, but restart failed: {start_err}"

    return {**base, "Result": result, "EncryptionAtHostVerified": verified, "Message": message}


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
    parser = argparse.ArgumentParser(description="Enable Encryption at host on existing Azure VMs in parallel from an Excel list.")
    parser.add_argument("--input", default="vm_list.xlsx", help="Input Excel file (columns: VMName, SubscriptionName, ResourceGroup)")
    parser.add_argument("--output", default="VM_EncryptionAtHost_Report.xlsx", help="Output Excel report path")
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

    log(f"About to deallocate, enable Encryption at host on, and restart {total} VM(s) from '{args.input}':")
    for r in rows:
        log(f"  - {r['VMName']}  (sub='{r['SubscriptionName']}', rg={r['ResourceGroup']})")
    log("NOTE: each VM will be stopped during this process and restarted afterwards - expect brief downtime.")

    if not args.dry_run and not args.yes:
        confirm = input(f"\nType 'yes' to proceed on these {total} VM(s): ").strip().lower()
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
                enable_encryption_at_host,
                credential,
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
