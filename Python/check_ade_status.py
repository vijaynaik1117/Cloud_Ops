"""
Azure Disk Encryption (ADE) Status Report  — v2 (fixed)
---------------------------------------------------------
Checks ADE status for all VMs across one or more subscriptions.

Key distinctions:
  • SSE encryption type  — server-side encryption, always present on managed disks.
                           Reported from the managed disk resource.
                           Values: EncryptionAtRestWithPlatformKey /
                                   EncryptionAtRestWithCustomerKey /
                                   EncryptionAtRestWithPlatformAndCustomerKeys
  • ADE (Azure Disk Encryption) — guest-OS level encryption via BitLocker (Windows)
                                   or dm-crypt (Linux), deployed as a VM extension.
                                   This is what the Azure portal shows as "+ ADE"
                                   in the "SSE with PMK & ADE" label.

So "SSE with PMK & ADE" = EncryptionAtRestWithPlatformKey (SSE) + ADE extension active.

Requirements:
    pip install azure-identity azure-mgmt-compute azure-mgmt-resource openpyxl

Authentication (any one of):
    - az login  (Azure CLI)
    - Environment vars: AZURE_CLIENT_ID, AZURE_TENANT_ID, AZURE_CLIENT_SECRET
    - Managed Identity
"""

import csv
import json
from datetime import datetime
from azure.identity import DefaultAzureCredential
from azure.mgmt.compute import ComputeManagementClient
from azure.mgmt.resource import SubscriptionClient


# ── Configuration ─────────────────────────────────────────────────────────────

# Leave empty to scan ALL accessible subscriptions, or list specific ones:
# SUBSCRIPTION_IDS = ["xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"]
SUBSCRIPTION_IDS = []

# Output: "csv", "json", or "both"
OUTPUT_FORMAT = "csv"

OUTPUT_FILE = f"ade_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}"


# ── ADE extension names ────────────────────────────────────────────────────────

ADE_EXTENSION_NAMES = {
    "AzureDiskEncryption",          # Windows
    "AzureDiskEncryptionForLinux",  # Linux
}


# ── Helpers ────────────────────────────────────────────────────────────────────

def get_subscriptions(credential):
    if SUBSCRIPTION_IDS:
        return [(sid, sid) for sid in SUBSCRIPTION_IDS]
    sub_client = SubscriptionClient(credential)
    return [
        (s.subscription_id, s.display_name)
        for s in sub_client.subscriptions.list()
    ]


def get_extension_type(ext):
    """
    Safely retrieve the extension type string from a VirtualMachineExtension object.
    The attribute was renamed across SDK versions; try all known names.
    Falls back to the extension's .name (which is typically set to the extension type).
    """
    for attr in ("virtual_machine_extension_type", "type_properties_type"):
        val = getattr(ext, attr, None)
        if val:
            return val
    # Last resort: the .name field (publishers usually set it == the type)
    return getattr(ext, "name", None) or ""


def check_ade_via_instance_view(compute_client, resource_group, vm_name):
    """
    Primary ADE check: get VM instance view and inspect extension statuses.
    Returns (ade_enabled: bool|None, detail: str, os_enc_status: str, data_enc_status: str)
    """
    try:
        vm_iv = compute_client.virtual_machines.get(
            resource_group, vm_name, expand="instanceView"
        )
        iv = vm_iv.instance_view
        if not iv or not iv.extensions:
            return False, "No extensions found in instance view", "Unknown", "Unknown"

        for ext in iv.extensions:
            ext_name = ext.name or ""
            if any(ade in ext_name for ade in ADE_EXTENSION_NAMES):
                # Collect top-level status messages
                statuses = [
                    f"{s.code}: {s.display_status}"
                    for s in (ext.statuses or [])
                    if s.display_status
                ]
                # Sub-statuses carry per-disk encryption state
                os_enc = "Unknown"
                data_enc = "Unknown"
                for ss in (ext.substatuses or []):
                    code = (ss.code or "").lower()
                    val = ss.display_status or ss.message or ""
                    if "osvolume" in code:
                        os_enc = val
                    elif "datavolume" in code:
                        data_enc = val
                detail = f"Extension '{ext_name}'"
                if statuses:
                    detail += " — " + "; ".join(statuses)
                return True, detail, os_enc, data_enc

        return False, "No ADE extension installed", "Not encrypted by ADE", "Not encrypted by ADE"

    except Exception as e:
        return None, f"Instance view error: {e}", "Unknown", "Unknown"


def check_ade_via_extension_list(compute_client, resource_group, vm_name):
    """
    Fallback ADE check: list extensions directly.
    Handles SDK version differences in attribute naming.
    Returns (ade_enabled: bool|None, detail: str)
    """
    try:
        result = compute_client.virtual_machine_extensions.list(resource_group, vm_name)
        for ext in (result.value or []):
            ext_type = get_extension_type(ext)
            if ext_type in ADE_EXTENSION_NAMES:
                pstate = getattr(ext, "provisioning_state", "") or ""
                return True, f"Extension '{ext_type}' — {pstate}"
        return False, "No ADE extension found"
    except Exception as e:
        return None, f"Extension list error: {e}"


def get_disk_sse_type(compute_client, disk_id):
    """
    Fetch SSE encryption type from the managed disk resource.
    This is independent of ADE — it reflects server-side encryption only.
    Returns a string like 'EncryptionAtRestWithPlatformKey'.
    """
    if not disk_id:
        return "Unmanaged/Unknown"
    try:
        parts = disk_id.split("/")
        rg = parts[parts.index("resourceGroups") + 1]
        disk_name = parts[-1]
        disk = compute_client.disks.get(rg, disk_name)
        enc = getattr(disk, "encryption", None)
        if enc:
            return str(enc.type or "Unknown")
        return "No SSE encryption info"
    except Exception as e:
        return f"Error: {e}"


def portal_label(sse_type: str, ade_enabled) -> str:
    """
    Reconstruct the portal encryption label shown in the Disks blade.
    Examples:
      EncryptionAtRestWithPlatformKey + ADE  -> 'SSE with PMK & ADE'
      EncryptionAtRestWithPlatformKey        -> 'SSE with PMK'
      EncryptionAtRestWithCustomerKey        -> 'SSE with CMK'
      EncryptionAtRestWithPlatformAndCustomerKeys -> 'SSE with PMK & CMK'
    """
    sse_map = {
        "EncryptionAtRestWithPlatformKey": "SSE with PMK",
        "EncryptionAtRestWithCustomerKey": "SSE with CMK",
        "EncryptionAtRestWithPlatformAndCustomerKeys": "SSE with PMK & CMK",
    }
    label = sse_map.get(sse_type, sse_type)
    if ade_enabled:
        label += " & ADE"
    return label


# ── Core scan ──────────────────────────────────────────────────────────────────

def scan_subscription(credential, subscription_id, subscription_name):
    compute_client = ComputeManagementClient(credential, subscription_id)
    rows = []

    print(f"\n[+] Subscription: {subscription_name} ({subscription_id})")
    vms = list(compute_client.virtual_machines.list_all())
    print(f"    Found {len(vms)} VMs")

    for vm in vms:
        id_parts = vm.id.split("/")
        rg = id_parts[id_parts.index("resourceGroups") + 1]
        print(f"    Checking: {vm.name} (RG: {rg})")

        # ── ADE check (instance view is primary; extension list is fallback) ──
        ade_enabled, ade_detail, os_enc_status, data_enc_status = \
            check_ade_via_instance_view(compute_client, rg, vm.name)

        if ade_enabled is None:
            # instance view failed — try extension list
            ade_enabled, ade_detail = check_ade_via_extension_list(compute_client, rg, vm.name)
            os_enc_status = data_enc_status = "Unknown (fallback used)"

        # ── OS disk ──
        os_disk = vm.storage_profile.os_disk if vm.storage_profile else None
        os_disk_name = (os_disk.name if os_disk else "N/A") or "N/A"
        os_disk_id = (os_disk.managed_disk.id
                      if os_disk and os_disk.managed_disk else None)
        os_disk_sse = get_disk_sse_type(compute_client, os_disk_id)

        # ── Data disks ──
        data_disks = (vm.storage_profile.data_disks or []) if vm.storage_profile else []

        os_type = "N/A"
        if vm.storage_profile and vm.storage_profile.os_disk:
            os_type = str(vm.storage_profile.os_disk.os_type or "N/A")

        base = {
            "Subscription": subscription_name,
            "Subscription ID": subscription_id,
            "Resource Group": rg,
            "VM Name": vm.name,
            "Location": vm.location,
            "VM Size": (vm.hardware_profile.vm_size if vm.hardware_profile else "N/A"),
            "OS Type": os_type,
            "ADE Extension Installed": ade_enabled,
            "ADE Extension Detail": ade_detail,
            # OS disk
            "OS Disk Name": os_disk_name,
            "OS Disk SSE Type": os_disk_sse,
            "OS Disk ADE Status": os_enc_status,
            "OS Disk Portal Label": portal_label(os_disk_sse, ade_enabled),
        }

        if not data_disks:
            base["Data Disk Name"] = "None"
            base["Data Disk LUN"] = "N/A"
            base["Data Disk SSE Type"] = "N/A"
            base["Data Disk ADE Status"] = "N/A"
            base["Data Disk Portal Label"] = "N/A"
            rows.append(base)
        else:
            for dd in data_disks:
                dd_id = dd.managed_disk.id if dd.managed_disk else None
                dd_sse = get_disk_sse_type(compute_client, dd_id)
                row = dict(base)
                row["Data Disk Name"] = dd.name or "N/A"
                row["Data Disk LUN"] = dd.lun
                row["Data Disk SSE Type"] = dd_sse
                row["Data Disk ADE Status"] = data_enc_status
                row["Data Disk Portal Label"] = portal_label(dd_sse, ade_enabled)
                rows.append(row)

    return rows


# ── Output ─────────────────────────────────────────────────────────────────────

def write_csv(rows, filename):
    if not rows:
        print("No data to write.")
        return
    filepath = filename + ".csv"
    with open(filepath, "w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)
    print(f"\n[✓] CSV saved: {filepath}")


def write_json(rows, filename):
    filepath = filename + ".json"
    with open(filepath, "w", encoding="utf-8") as f:
        json.dump(rows, f, indent=2, default=str)
    print(f"[✓] JSON saved: {filepath}")


def print_summary(rows):
    total_vms = len({(r["Subscription ID"], r["VM Name"]) for r in rows})
    ade_vms = len({
        (r["Subscription ID"], r["VM Name"])
        for r in rows if r["ADE Extension Installed"] is True
    })
    print("\n" + "=" * 60)
    print("SUMMARY")
    print("=" * 60)
    print(f"  Total VMs scanned      : {total_vms}")
    print(f"  VMs with ADE           : {ade_vms}")
    print(f"  VMs WITHOUT ADE        : {total_vms - ade_vms}")
    print("\n  Sample portal labels (data disks):")
    seen = set()
    for r in rows:
        key = (r["VM Name"], r.get("Data Disk Name", ""))
        if key in seen or r.get("Data Disk Name") in ("None", "N/A", None):
            continue
        seen.add(key)
        print(f"    {r['VM Name']} / {r['Data Disk Name']} → {r['Data Disk Portal Label']}")
    print("=" * 60)


# ── Entry point ────────────────────────────────────────────────────────────────

def main():
    print("Azure Disk Encryption (ADE) Report  v2")
    print("=" * 40)
    credential = DefaultAzureCredential()
    subscriptions = get_subscriptions(credential)
    print(f"Scanning {len(subscriptions)} subscription(s)...")

    all_rows = []
    for sub_id, sub_name in subscriptions:
        rows = scan_subscription(credential, sub_id, sub_name)
        all_rows.extend(rows)

    print_summary(all_rows)

    if OUTPUT_FORMAT in ("csv", "both"):
        write_csv(all_rows, OUTPUT_FILE)
    if OUTPUT_FORMAT in ("json", "both"):
        write_json(all_rows, OUTPUT_FILE)


if __name__ == "__main__":
    main()