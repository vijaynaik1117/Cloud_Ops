#!/usr/bin/env python3
"""
convert_patch_failures_to_action_list.py

Turns a "VM_PatchUpdate_<timestamp>_Results.csv" export (columns:
VMName, SubscriptionName, ResourceGroup, Status, Reason - the format
produced by whatever job is generating your VM_PatchUpdate_*.csv files)
into the action-list schema remediate_unsupported_vms.ps1 expects
(VMName, SubscriptionId, ResourceGroup, OSType, ManagementType,
PatchedByAUM, RecommendedAction).

Only FAILED rows whose Reason is the classic
"The selected VM image is not supported for VM Guest patch operations"
error are remediable by Run Command (that's the whole point of this
pipeline: AUM can't patch these, so we push the OS's own update
service instead). Everything else (stale/deleted VMs, generalized VMs,
non-Windows VMs skipped upstream, anything unrecognized) is written to
a separate exceptions file so nothing silently falls off the list.

Usage
-----
    python convert_patch_failures_to_action_list.py VM_PatchUpdate_20260701_165603_Results.csv

    python convert_patch_failures_to_action_list.py VM_PatchUpdate_20260701_165603_Results.csv \\
        --output unsupported_vms_action_list.csv \\
        --exceptions patch_exceptions_needing_review.csv

Then feed the output straight into the remediation script:
    .\\remediate_unsupported_vms.ps1 -ActionCsv unsupported_vms_action_list.csv -WhatIf
    .\\remediate_unsupported_vms.ps1 -ActionCsv unsupported_vms_action_list.csv -Mode Windows

Note on SubscriptionId
-----------------------
This source file only has SubscriptionName, not the subscription GUID.
The output's "SubscriptionId" column is populated with the *name* --
remediate_unsupported_vms.ps1 has been updated to resolve either a
name or a GUID when it switches Azure context, so this is safe to feed
in directly.
"""

import argparse
import re
import sys

import pandas as pd

ACTION_LIST_COLUMNS = [
    "VMName", "SubscriptionId", "ResourceGroup", "OSType",
    "ManagementType", "PatchedByAUM", "RecommendedAction",
]

EXCEPTION_COLUMNS = [
    "VMName", "SubscriptionName", "ResourceGroup", "Status",
    "ExceptionCategory", "RecommendedNextStep", "OriginalReason",
]

UNSUPPORTED_IMAGE_PATTERN = re.compile(r"not supported for VM Guest patch operations", re.IGNORECASE)
VM_NOT_FOUND_PATTERN = re.compile(r"VM not found", re.IGNORECASE)
GENERALIZED_PATTERN = re.compile(r"generalized", re.IGNORECASE)
NOT_WINDOWS_PATTERN = re.compile(r"Not a Windows VM", re.IGNORECASE)


def first_line(text):
    if not isinstance(text, str):
        return ""
    return text.split("\n")[0].strip()


def infer_os_type(reason):
    if not isinstance(reason, str):
        return "Unknown"
    if "windowsConfiguration" in reason:
        return "Windows"
    if "linuxConfiguration" in reason:
        return "Linux"
    return "Unknown"


def classify_row(row):
    """Returns (bucket, os_type) where bucket is one of:
    'remediable', 'stale', 'generalized', 'not_windows', 'other_failed', 'success'
    """
    status = str(row.get("Status", "")).strip().upper()
    reason = row.get("Reason", "")

    if status == "SUCCESS":
        return "success", None
    if status == "SKIPPED" and NOT_WINDOWS_PATTERN.search(str(reason)):
        return "not_windows", None
    if status == "FAILED":
        if UNSUPPORTED_IMAGE_PATTERN.search(str(reason)):
            return "remediable", infer_os_type(reason)
        if VM_NOT_FOUND_PATTERN.search(str(reason)):
            return "stale", None
        if GENERALIZED_PATTERN.search(str(reason)):
            return "generalized", None
        return "other_failed", None
    return "other_failed", None


def build_action_and_exceptions(df):
    action_rows = []
    exception_rows = []

    for _, row in df.iterrows():
        bucket, os_type = classify_row(row)
        vm_name = row.get("VMName")
        sub_name = row.get("SubscriptionName")
        rg = row.get("ResourceGroup")
        status = row.get("Status")
        reason = first_line(row.get("Reason"))

        if bucket == "success":
            continue

        if bucket == "remediable":
            if os_type == "Unknown":
                # Can't safely pick a Windows vs Linux remediation script - review manually.
                exception_rows.append({
                    "VMName": vm_name, "SubscriptionName": sub_name, "ResourceGroup": rg,
                    "Status": status, "ExceptionCategory": "Unsupported image, OS type unclear",
                    "RecommendedNextStep": "Confirm OS type manually, then add to action list by hand",
                    "OriginalReason": reason,
                })
                continue
            action_rows.append({
                "VMName": vm_name,
                "SubscriptionId": sub_name,  # name; script resolves name-or-GUID
                "ResourceGroup": rg,
                "OSType": os_type,
                "ManagementType": "Azure VM",
                "PatchedByAUM": "No - unsupported image",
                "RecommendedAction": (
                    f"Run Command: enable OS-level {os_type} auto-update "
                    f"(remediate_unsupported_vms.ps1 -Mode {os_type})"
                ),
            })
        elif bucket == "stale":
            exception_rows.append({
                "VMName": vm_name, "SubscriptionName": sub_name, "ResourceGroup": rg,
                "Status": status, "ExceptionCategory": "VM not found (stale/deleted resource)",
                "RecommendedNextStep": "Remove from patch tracking / confirm VM was decommissioned",
                "OriginalReason": reason,
            })
        elif bucket == "generalized":
            exception_rows.append({
                "VMName": vm_name, "SubscriptionName": sub_name, "ResourceGroup": rg,
                "Status": status, "ExceptionCategory": "VM is generalized (no running OS)",
                "RecommendedNextStep": "Not remediable via Run Command until re-specialized/deployed; track separately",
                "OriginalReason": reason,
            })
        elif bucket == "not_windows":
            exception_rows.append({
                "VMName": vm_name, "SubscriptionName": sub_name, "ResourceGroup": rg,
                "Status": status, "ExceptionCategory": "Skipped upstream: not a Windows VM",
                "RecommendedNextStep": "Informational only - re-run this VM through the Linux path if it also needs remediation",
                "OriginalReason": reason,
            })
        else:  # other_failed
            exception_rows.append({
                "VMName": vm_name, "SubscriptionName": sub_name, "ResourceGroup": rg,
                "Status": status, "ExceptionCategory": "Unrecognized failure reason",
                "RecommendedNextStep": "Manual review required",
                "OriginalReason": reason,
            })

    action_df = pd.DataFrame(action_rows, columns=ACTION_LIST_COLUMNS)
    exceptions_df = pd.DataFrame(exception_rows, columns=EXCEPTION_COLUMNS)
    return action_df, exceptions_df


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("input_csv", help="Path to the VM_PatchUpdate_*_Results.csv export")
    parser.add_argument("--output", default="unsupported_vms_action_list.csv",
                         help="Where to write the remediate_unsupported_vms.ps1-ready action list")
    parser.add_argument("--exceptions", default="patch_exceptions_needing_review.csv",
                         help="Where to write everything that needs a human, not Run Command")
    args = parser.parse_args()

    df = pd.read_csv(args.input_csv)
    missing = {"VMName", "SubscriptionName", "ResourceGroup", "Status", "Reason"} - set(df.columns)
    if missing:
        sys.exit(f"Input CSV is missing expected column(s): {sorted(missing)}")

    action_df, exceptions_df = build_action_and_exceptions(df)

    action_df.to_csv(args.output, index=False)
    exceptions_df.to_csv(args.exceptions, index=False)

    total = len(df)
    print(f"Read {total} row(s) from {args.input_csv}", file=sys.stderr)
    print(f"  Remediable (unsupported image, Run Command applicable): {len(action_df)} -> {args.output}", file=sys.stderr)
    print(f"  Needs human review / not Run-Command-able: {len(exceptions_df)} -> {args.exceptions}", file=sys.stderr)
    print(f"  Already SUCCESS (ignored): {(df['Status'].astype(str).str.upper() == 'SUCCESS').sum()}", file=sys.stderr)
    if not exceptions_df.empty:
        print("\n  Exception breakdown:", file=sys.stderr)
        for cat, n in exceptions_df["ExceptionCategory"].value_counts().items():
            print(f"    - {cat}: {n}", file=sys.stderr)


if __name__ == "__main__":
    main()
