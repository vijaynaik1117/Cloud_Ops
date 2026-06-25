#!/usr/bin/env python3
"""
encryption_check.py
-----------------------------------------------------------------------------
Python equivalent of encryption_check.ps1

Purpose : For each VM listed in the input CSV, check whether
          "Encryption at Host" is Enabled or Disabled (via the VM's
          SecurityProfile.encryptionAtHost property), grouped/processed
          per subscription, and write the result to an output CSV.

Input CSV columns required : VMName, ResourceGroup, SubscriptionId
                              (SubscriptionId can be a Name OR an ID)

Output CSV columns         : VMName, Subscription, ResourceGroup,
                              EncryptionAtHost, Error

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-resource pandas

Usage:
    python encryption_check.py
    python encryption_check.py --input vm_list.csv --output encryption_at_host_audit.csv
"""

import argparse
import sys
from datetime import datetime

import pandas as pd
from azure.identity import AzureCliCredential, InteractiveBrowserCredential
from azure.mgmt.resource import SubscriptionClient
from azure.mgmt.compute import ComputeManagementClient


# -----------------------------------------------------------------------------
# CONFIG (defaults — overridable via CLI args)
# -----------------------------------------------------------------------------
DEFAULT_INPUT  = "vm_list.csv"
DEFAULT_OUTPUT = f"encryption_at_host_audit_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv"


# -----------------------------------------------------------------------------
# Authentication — equivalent of Connect-AzAccount
# -----------------------------------------------------------------------------
def get_credential(interactive: bool = False):
    """
    AzureCliCredential reuses an existing 'az login' session (closest
    equivalent to Connect-AzAccount's interactive browser flow already
    being done). Pass --interactive to force a browser login instead.
    """
    if interactive:
        print("🔵 Opening browser for interactive login...")
        return InteractiveBrowserCredential()
    else:
        print("🔵 Using existing Azure CLI session (run 'az login' first if needed)...")
        return AzureCliCredential()


# -----------------------------------------------------------------------------
# Resolve Subscription Name -> ID  (equivalent of $subMap)
# -----------------------------------------------------------------------------
def build_subscription_map(credential) -> dict:
    sub_client = SubscriptionClient(credential)
    sub_map = {}
    for sub in sub_client.subscriptions.list():
        sub_map[sub.display_name] = sub.subscription_id
        sub_map[sub.subscription_id] = sub.subscription_id
    return sub_map


# -----------------------------------------------------------------------------
# Core check — equivalent of $vmObj.SecurityProfile.EncryptionAtHost
# -----------------------------------------------------------------------------
def check_encryption_at_host(compute_client: ComputeManagementClient,
                              resource_group: str, vm_name: str) -> str:
    """
    Returns 'Enabled', 'Disabled', or raises on error (caller handles it).
    Mirrors the PS logic exactly:
        if (-not $enc) -> Disabled
        else           -> Enabled
    """
    vm = compute_client.virtual_machines.get(resource_group, vm_name)

    enc = None
    if vm.security_profile is not None:
        enc = vm.security_profile.encryption_at_host

    return "Enabled" if enc else "Disabled"


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Check Encryption-At-Host status for VMs listed in a CSV"
    )
    parser.add_argument("--input",  default=DEFAULT_INPUT,  help="Input CSV (VMName, ResourceGroup, SubscriptionId)")
    parser.add_argument("--output", default=DEFAULT_OUTPUT, help="Output CSV path")
    parser.add_argument("--interactive", action="store_true", help="Force interactive browser login")
    args = parser.parse_args()

    # ── Load input CSV ────────────────────────────────────────
    try:
        vms_df = pd.read_csv(args.input)
    except FileNotFoundError:
        print(f"❌ Input file not found: {args.input}")
        sys.exit(1)

    vms_df.columns = vms_df.columns.str.strip()
    required_cols = ["VMName", "ResourceGroup", "SubscriptionId"]
    missing = [c for c in required_cols if c not in vms_df.columns]
    if missing:
        print(f"❌ Missing required column(s) in input CSV: {missing}")
        print(f"   Found columns: {vms_df.columns.tolist()}")
        sys.exit(1)

    # ── Authenticate (Connect-AzAccount equivalent) ───────────
    credential = get_credential(interactive=args.interactive)

    # ── Resolve subscription Name -> ID ───────────────────────
    print("🔵 Resolving subscriptions...")
    sub_map = build_subscription_map(credential)

    # ── Group by SubscriptionId (Group-Object SubscriptionId) ─
    results = []
    grouped = vms_df.groupby("SubscriptionId")

    for sub_input, group in grouped:
        sub_id = sub_map.get(sub_input)

        if not sub_id:
            print(f"❌ Subscription not found: {sub_input}")
            for _, vm_row in group.iterrows():
                results.append({
                    "VMName"          : vm_row["VMName"],
                    "Subscription"    : sub_input,
                    "ResourceGroup"   : vm_row["ResourceGroup"],
                    "EncryptionAtHost": "Error",
                    "Error"           : "Subscription not found"
                })
            continue

        print(f"\n🔵 Switching to Subscription: {sub_input}")

        try:
            compute_client = ComputeManagementClient(credential, sub_id)
        except Exception as e:
            print(f"❌ Cannot access subscription: {sub_input}")
            for _, vm_row in group.iterrows():
                results.append({
                    "VMName"          : vm_row["VMName"],
                    "Subscription"    : sub_input,
                    "ResourceGroup"   : vm_row["ResourceGroup"],
                    "EncryptionAtHost": "Error",
                    "Error"           : str(e)
                })
            continue

        # ── Process each VM in this subscription group ───────
        for _, vm_row in group.iterrows():
            vm_name = vm_row["VMName"]
            rg      = vm_row["ResourceGroup"]

            print(f"➡ Processing VM: {vm_name}")

            try:
                status = check_encryption_at_host(compute_client, rg, vm_name)
                results.append({
                    "VMName"          : vm_name,
                    "Subscription"    : sub_input,
                    "ResourceGroup"   : rg,
                    "EncryptionAtHost": status,
                    "Error"           : ""
                })
            except Exception as e:
                results.append({
                    "VMName"          : vm_name,
                    "Subscription"    : sub_input,
                    "ResourceGroup"   : rg,
                    "EncryptionAtHost": "Error",
                    "Error"           : str(e)
                })

    # ── Export results ────────────────────────────────────────
    results_df = pd.DataFrame(results, columns=[
        "VMName", "Subscription", "ResourceGroup", "EncryptionAtHost", "Error"
    ])
    results_df.to_csv(args.output, index=False)

    # ── Summary ───────────────────────────────────────────────
    print("\n" + "=" * 60)
    print(f"✅ Report generated: {args.output}")
    print("=" * 60)
    print(f"  Total VMs : {len(results_df)}")
    print(f"  Enabled   : {(results_df['EncryptionAtHost'] == 'Enabled').sum()}")
    print(f"  Disabled  : {(results_df['EncryptionAtHost'] == 'Disabled').sum()}")
    print(f"  Errors    : {(results_df['EncryptionAtHost'] == 'Error').sum()}")


if __name__ == "__main__":
    main()
