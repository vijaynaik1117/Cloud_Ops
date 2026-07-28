#!/usr/bin/env python3
"""
remediate_unsupported_vms.py

Python equivalent of remediate_unsupported_vms.ps1. Reads the action-list
CSV (from patch_compliance_report.py or convert_patch_failures_to_action_list.py)
and, for every row whose RecommendedAction contains "Run Command", pushes a
script into the guest OS that turns on the guest's OWN update service:

    Windows -> Windows Update (WUAU policy keys), pointed at an internal
               WSUS server if --wu-server is given
    Linux   -> dnf-automatic / yum-cron / unattended-upgrades, whichever
               matches the distro found on the box at runtime

This does NOT try to make Azure Update Manager (AUM) manage the VM. It is
the documented fallback for VMs whose image AUM has flagged Unsupported /
UnableToDetermine: AUM cannot orchestrate the OS directly, so the OS is
told to patch itself, and the resulting Windows Update / package-manager
logs are what you then ship to Log Analytics for visibility.

Works against both native Azure VMs (azure-mgmt-compute Run Command) and
Azure Arc-enabled servers (azure-mgmt-hybridcompute Machine Run Command) --
the ManagementType column in the CSV picks which API is used per row.

Install
-------
    pip install azure-identity azure-mgmt-compute azure-mgmt-hybridcompute \\
                 azure-mgmt-subscription pandas --break-system-packages

Usage
-----
    # Always dry-run first - touches nothing, just prints what would happen
    python remediate_unsupported_vms.py --action-csv unsupported_vms_action_list.csv --dry-run

    # Live run, only the Windows machines
    python remediate_unsupported_vms.py --action-csv unsupported_vms_action_list.csv --mode Windows

    # Live run, point Windows machines at an internal WSUS server
    python remediate_unsupported_vms.py --action-csv unsupported_vms_action_list.csv \\
        --wu-server http://wsus.contoso.com:8530

    # Skip the interactive confirmation prompt (e.g. from an Automation runbook)
    python remediate_unsupported_vms.py --action-csv unsupported_vms_action_list.csv --yes

Auth
----
Uses DefaultAzureCredential (az login / managed identity / service principal
env vars), same as patch_compliance_report.py. Needs Virtual Machine
Contributor on Azure VM subscriptions and a role granting
Microsoft.HybridCompute/machines/runCommands/write on Arc subscriptions --
Run Command needs write, Reader alone is not enough.

Subscription column
--------------------
The action-list CSV's SubscriptionId column may contain either a real
subscription GUID (from patch_compliance_report.py) or a subscription NAME
(from convert_patch_failures_to_action_list.py, since that source export
only has names). This script resolves either transparently.
"""

import argparse
import csv
import re
import sys
from datetime import datetime, timezone

GUID_RE = re.compile(r"^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$")

# ---------------------------------------------------------------------------
# Guest-side scripts (same remediation logic as remediate_unsupported_vms.ps1)
# ---------------------------------------------------------------------------

WINDOWS_SCRIPT_TEMPLATE = r"""
$auKey = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU"
New-Item -Path $auKey -Force | Out-Null
Set-ItemProperty -Path $auKey -Name "NoAutoUpdate" -Value 0 -Type DWord
Set-ItemProperty -Path $auKey -Name "AUOptions" -Value 4 -Type DWord             # 4 = auto download & schedule install
Set-ItemProperty -Path $auKey -Name "ScheduledInstallDay" -Value 0 -Type DWord   # 0 = every day
Set-ItemProperty -Path $auKey -Name "ScheduledInstallTime" -Value 3 -Type DWord

__WU_SERVER_BLOCK__

Restart-Service wuauserv -Force -ErrorAction SilentlyContinue
try {
    (New-Object -ComObject Microsoft.Update.AutoUpdate).DetectNow()
} catch {
    Start-Process -FilePath "UsoClient.exe" -ArgumentList "StartScan" -ErrorAction SilentlyContinue
}
Write-Output "Windows Update policy applied; detection scan triggered."
""".strip()

WU_SERVER_BLOCK_TEMPLATE = """
$wuKey = "HKLM:\\SOFTWARE\\Policies\\Microsoft\\Windows\\WindowsUpdate"
New-Item -Path $wuKey -Force | Out-Null
Set-ItemProperty -Path $wuKey -Name "WUServer" -Value "{wu_server}"
Set-ItemProperty -Path $wuKey -Name "WUStatusServer" -Value "{wu_server}"
Set-ItemProperty -Path $auKey -Name "UseWUServer" -Value 1 -Type DWord
""".strip()

LINUX_SCRIPT = r"""#!/bin/bash
set -e
. /etc/os-release
echo "Detected distro: $ID"

case "$ID" in
  ubuntu|debian)
    apt-get update -y
    apt-get install -y unattended-upgrades
    dpkg-reconfigure -f noninteractive unattended-upgrades
    systemctl enable --now unattended-upgrades
    echo "unattended-upgrades enabled."
    ;;
  rhel|centos|almalinux|rocky)
    if command -v dnf >/dev/null 2>&1; then
      dnf install -y dnf-automatic
      sed -i 's/^apply_updates.*/apply_updates = yes/' /etc/dnf/automatic.conf
      systemctl enable --now dnf-automatic.timer
      echo "dnf-automatic enabled."
    else
      yum install -y yum-cron
      sed -i 's/^apply_updates.*/apply_updates = yes/' /etc/yum/yum-cron.conf
      systemctl enable --now yum-cron
      echo "yum-cron enabled."
    fi
    ;;
  sles|opensuse*)
    zypper install -y yast2-online-update-configuration
    echo "SUSE detected: configure via 'yast online_update_configuration' policy; manual step required."
    ;;
  *)
    echo "Unrecognized distro ($ID) - no auto-update mechanism configured, review manually."
    exit 1
    ;;
esac
""".strip()


def build_windows_script(wu_server):
    block = WU_SERVER_BLOCK_TEMPLATE.format(wu_server=wu_server) if wu_server else ""
    return WINDOWS_SCRIPT_TEMPLATE.replace("__WU_SERVER_BLOCK__", block)


# ---------------------------------------------------------------------------
# Subscription name/GUID resolution
# ---------------------------------------------------------------------------

def build_subscription_resolver(credential):
    """Returns a function that maps a subscription name-or-GUID to a GUID,
    fetching the tenant's subscription list from Azure only once, and only
    if a non-GUID value is actually encountered."""
    cache = {}

    def resolve(value):
        if GUID_RE.match(value or ""):
            return value
        if not cache:
            from azure.mgmt.subscription import SubscriptionClient
            sub_client = SubscriptionClient(credential)
            for s in sub_client.subscriptions.list():
                cache[s.display_name] = s.subscription_id
        if value in cache:
            return cache[value]
        raise ValueError(f"Could not resolve subscription '{value}' to a subscription ID "
                          f"(not a GUID and not found by display name).")

    return resolve


# ---------------------------------------------------------------------------
# Per-machine remediation
# ---------------------------------------------------------------------------

def remediate_azure_vm(compute_client_cache, sub_id, resource_group, vm_name, os_type, wu_server, dry_run):
    if dry_run:
        return "DryRun", f"Would push {os_type} auto-update script via Run Command"

    if sub_id not in compute_client_cache:
        # credential is captured in closure via functools.partial in main()
        raise RuntimeError("internal error: compute client cache not primed")

    client = compute_client_cache[sub_id]
    is_windows = os_type.lower() == "windows"
    command_id = "RunPowerShellScript" if is_windows else "RunShellScript"
    script_text = build_windows_script(wu_server) if is_windows else LINUX_SCRIPT

    poller = client.virtual_machines.begin_run_command(
        resource_group,
        vm_name,
        parameters={"command_id": command_id, "script": script_text.splitlines()},
    )
    result = poller.result()
    messages = [item.message for item in (result.value or []) if getattr(item, "message", None)]
    return "Submitted", " | ".join(messages) if messages else "No output returned"


# Verified against the installed azure-mgmt-hybridcompute==9.0.0: this SDK version has NO
# operation group for Machine Run Command at all (only machines, machine_extensions,
# license_profiles, etc. - confirmed by inspecting the client's __init__). The ARM REST API
# for it (Microsoft.HybridCompute/machines/runCommands) does exist, so this talks to it
# directly instead of going through the (currently incomplete) mgmt SDK. Re-check
# HYBRIDCOMPUTE_RUNCOMMAND_API_VERSION against
# https://learn.microsoft.com/en-us/rest/api/hybridcompute/machine-run-commands/create-or-update
# periodically, and swap this back to the SDK once that operation group ships.
HYBRIDCOMPUTE_RUNCOMMAND_API_VERSION = "2024-07-10"
ARM_BASE_URL = "https://management.azure.com"


def remediate_arc_machine(hybrid_client_cache, sub_id, resource_group, machine_name, os_type, wu_server, dry_run,
                           credential=None):
    if dry_run:
        return "DryRun", f"Would push {os_type} auto-update script via Machine Run Command (direct REST call)"

    if sub_id not in hybrid_client_cache:
        raise RuntimeError("internal error: hybridcompute client cache not primed")

    import requests

    client = hybrid_client_cache[sub_id]
    is_windows = os_type.lower() == "windows"
    script_text = build_windows_script(wu_server) if is_windows else LINUX_SCRIPT
    run_command_name = f"remediate-{datetime.now(timezone.utc).strftime('%Y%m%d%H%M%S')}"

    # Location still comes from the SDK - MachinesOperations.get is confirmed present.
    machine = client.machines.get(resource_group, machine_name)

    token = credential.get_token("https://management.azure.com/.default").token
    url = (
        f"{ARM_BASE_URL}/subscriptions/{sub_id}/resourceGroups/{resource_group}"
        f"/providers/Microsoft.HybridCompute/machines/{machine_name}"
        f"/runCommands/{run_command_name}?api-version={HYBRIDCOMPUTE_RUNCOMMAND_API_VERSION}"
    )
    body = {
        "location": machine.location,
        "properties": {
            "source": {"script": script_text},
            "timeoutInSeconds": 600,
        },
    }
    resp = requests.put(url, json=body, headers={"Authorization": f"Bearer {token}"}, timeout=30)
    resp.raise_for_status()
    return "Submitted", f"MachineRunCommand={run_command_name}, HTTP {resp.status_code} (async - poll the same URL with GET for completion)"


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def load_action_rows(csv_path, mode):
    rows = []
    with open(csv_path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            if "Run Command" not in (row.get("RecommendedAction") or ""):
                continue
            if mode != "All" and row.get("OSType", "").strip().lower() != mode.lower():
                continue
            rows.append(row)
    return rows


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--action-csv", default="unsupported_vms_action_list.csv",
                         help="Path to the action-list CSV")
    parser.add_argument("--results-csv", default="remediation_results.csv",
                         help="Where to write per-machine outcomes")
    parser.add_argument("--mode", choices=["All", "Windows", "Linux"], default="All",
                         help="Restrict this run to one OS family")
    parser.add_argument("--wu-server", default=None,
                         help="Internal WSUS server URL (e.g. http://wsus.contoso.com:8530); "
                              "Windows machines will be pointed at it instead of public Windows Update")
    parser.add_argument("--dry-run", action="store_true",
                         help="Print what would happen; make no Azure calls, no changes")
    parser.add_argument("--yes", action="store_true",
                         help="Skip the interactive confirmation prompt before a live run")
    args = parser.parse_args()

    rows = load_action_rows(args.action_csv, args.mode)
    if not rows:
        print(f"No rows in {args.action_csv} match Mode='{args.mode}' with a Run Command remediation. Nothing to do.",
              file=sys.stderr)
        return

    print(f"{len(rows)} machine(s) queued for remediation (Mode={args.mode}, dry_run={args.dry_run}).")

    if not args.dry_run and not args.yes:
        confirm = input(f"This will push Run Commands to {len(rows)} machine(s). Type 'yes' to continue: ")
        if confirm.strip().lower() != "yes":
            print("Aborted.", file=sys.stderr)
            return

    credential = None
    resolve_sub = None
    compute_clients = {}
    hybrid_clients = {}

    if not args.dry_run:
        from azure.identity import DefaultAzureCredential
        from azure.mgmt.compute import ComputeManagementClient
        from azure.mgmt.hybridcompute import HybridComputeManagementClient

        credential = DefaultAzureCredential()
        resolve_sub = build_subscription_resolver(credential)

    results = []
    for row in rows:
        vm_name = row["VMName"]
        rg = row["ResourceGroup"]
        os_type = row.get("OSType", "Unknown")
        mgmt_type = row.get("ManagementType", "Azure VM")
        raw_sub = row["SubscriptionId"]

        target = f"{vm_name} (sub: {raw_sub}, rg: {rg}, {mgmt_type})"
        status, detail = "Skipped", ""

        try:
            if args.dry_run:
                if mgmt_type == "Azure Arc":
                    status, detail = remediate_arc_machine(hybrid_clients, None, rg, vm_name, os_type, args.wu_server, True)
                else:
                    status, detail = remediate_azure_vm(compute_clients, None, rg, vm_name, os_type, args.wu_server, True)
            else:
                sub_id = resolve_sub(raw_sub)

                if mgmt_type == "Azure Arc":
                    if sub_id not in hybrid_clients:
                        hybrid_clients[sub_id] = HybridComputeManagementClient(credential, sub_id)
                    status, detail = remediate_arc_machine(hybrid_clients, sub_id, rg, vm_name, os_type, args.wu_server,
                                                             False, credential=credential)
                else:
                    if sub_id not in compute_clients:
                        compute_clients[sub_id] = ComputeManagementClient(credential, sub_id)
                    status, detail = remediate_azure_vm(compute_clients, sub_id, rg, vm_name, os_type, args.wu_server, False)

            print(f"  [{status}] {target}")

        except Exception as exc:  # noqa: BLE001 - want every failure captured, not just Azure SDK errors
            status, detail = "Failed", str(exc)
            print(f"  [FAILED] {target} -> {detail}", file=sys.stderr)

        results.append({
            "Timestamp": datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S"),
            "VMName": vm_name,
            "SubscriptionId": raw_sub,
            "ResourceGroup": rg,
            "ManagementType": mgmt_type,
            "OSType": os_type,
            "Status": status,
            "Detail": detail,
        })

    with open(args.results_csv, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(results[0].keys()))
        writer.writeheader()
        writer.writerows(results)

    print(f"\nDone. Results written to {args.results_csv}")
    print("Re-run patch_compliance_report.py after the next assessment cycle to confirm compliance improved.")


if __name__ == "__main__":
    main()
