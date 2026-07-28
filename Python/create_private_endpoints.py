#!/usr/bin/env python3
"""
create_private_endpoints.py

Creates private endpoints for datalake (ADLS Gen2) storage accounts, following the
internal SOP "Creating storage account with private endpoint and enabling kerberos entra":

  1. Disable public network access on the storage account (SOP step: Networking -> Disable).
  2. Create a private endpoint per storage sub-resource (blob, dfs), targeting the
     given VNet/subnet.

Per the request, DNS configuration (private DNS zone integration / DNS zone group) is
INTENTIONALLY SKIPPED. This mirrors selecting "No" for "Integrate with private DNS zone"
in the portal and not adding a DNS zone group afterwards. DNS records must be created
separately (e.g. on-prem DNS / manual host entries) if needed.

Requirements:
  - Azure CLI ("az") installed and available on PATH.
  - Already logged in (`az login`) with access to all subscriptions listed below.
  - Contributor (or equivalent) rights on the target resource groups / vnets.

Usage:
  python create_private_endpoints.py            # executes for real
  python create_private_endpoints.py --dry-run  # only prints the az commands, no changes
"""

import argparse
import json
import shutil
import subprocess
import sys

# Resolve the real az executable (on Windows "az" is az.cmd; subprocess.run()
# won't find it without shell resolution, so look up the full path once here).
AZ = shutil.which("az")
if AZ is None:
    sys.exit(
        "ERROR: Could not find 'az' on PATH. Install the Azure CLI and make sure "
        "it is on PATH (open a new terminal after installing), then re-run."
    )

# ---------------------------------------------------------------------------
# Configuration - one entry per storage account that needs private endpoint(s)
# ---------------------------------------------------------------------------
CONFIGS = [
    {
        "subscription": "CIP-ES-PG-P-ADMP",
        "resource_group": "RG-ES-PG-P",
        "storage_account": "dlsadcespgstddockd",
        "vnet": "VNET01-ES-PG-VNET-D",
        "subnet": "SUB01-VNET01-ES-PG-DEFAULT-D",
        "sub_resources": ["blob", "dfs"],
    },
    {
        "subscription": "CIP-ES-PG-P-ADMP",
        "resource_group": "RG-ES-PG-P",
        "storage_account": "dlsadcespgstddockp",
        "vnet": "VNET01-ES-PG-VNET-P",
        "subnet": "SUB01-VNET01-ES-PG-DEFAULT-P",
        "sub_resources": ["blob", "dfs"],
    },
    {
        "subscription": "alz-pl-gp-d-dmap",
        "resource_group": "rg-euw-pl-gp-d-dmap",
        "storage_account": "dlsadcplgpstddockd",
        "vnet": "vnet-euw-pl-gp-d-dmap",
        "subnet": "snet-euw-pl-gp-d-dmapprivep",
        "sub_resources": ["blob", "dfs"],
    },
    {
        "subscription": "alz-pl-gp-p-dmap",
        "resource_group": "rg-euw-pl-gp-p-dmap",
        "storage_account": "dlsadcplgpstddockp",
        "vnet": "vnet-euw-pl-gp-p-dmap",
        "subnet": "snet-euw-pl-gp-p-dmapprivep",
        "sub_resources": ["blob", "dfs"],
    },
]


def run(cmd, dry_run):
    """Run an az cli command (list of args). Returns stdout (str)."""
    printable = " ".join(cmd)
    print(f"  $ {printable}")
    if dry_run:
        return ""
    result = subprocess.run(cmd, capture_output=True, text=True)
    if result.returncode != 0:
        raise RuntimeError(f"Command failed: {printable}\n{result.stderr.strip()}")
    return result.stdout.strip()


def pe_name(subnet: str, sub_resource: str) -> str:
    """
    Naming convention: reuse the subnet name with the 'snet-' prefix swapped for
    'pe-' and the target sub-resource appended, so each sub-resource gets a
    distinct, traceable private endpoint name.
    e.g. snet-euw-fr-pg-p-dmapprivep + blob -> pe-euw-fr-pg-p-dmapprivep-blob
    Adjust this function if your org has a different naming standard.
    """
    base = subnet.replace("snet-", "pe-", 1)
    return f"{base}-{sub_resource}"


def process_config(cfg, dry_run):
    sub = cfg["subscription"]
    rg = cfg["resource_group"]
    sa = cfg["storage_account"]
    vnet = cfg["vnet"]
    subnet = cfg["subnet"]
    sub_resources = cfg["sub_resources"]

    print(f"\n=== {sa} ({sub} / {rg}) ===")

    # 1. Set subscription context
    run([AZ, "account", "set", "--subscription", sub], dry_run)

    # 2. Look up storage account resource id + location (needed for the private endpoint)
    if dry_run:
        storage_id = f"/subscriptions/<{sub}>/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}"
        location = "<auto-detected>"
    else:
        storage_id = run(
            [AZ, "storage", "account", "show", "--name", sa, "--resource-group", rg, "--query", "id", "-o", "tsv"],
            dry_run,
        )
        location = run(
            [AZ, "storage", "account", "show", "--name", sa, "--resource-group", rg, "--query", "location", "-o", "tsv"],
            dry_run,
        )

    # 3. Disable public network access (SOP: Networking tab -> Disable)
    run(
        [AZ, "storage", "account", "update", "--name", sa, "--resource-group", rg, "--public-network-access", "Disabled"],
        dry_run,
    )

    # 4. Create one private endpoint per sub-resource (blob, dfs). DNS configuration
    #    is intentionally skipped - no --private-dns-zone / dns zone group is added.
    for sub_resource in sub_resources:
        name = pe_name(subnet, sub_resource)
        conn_name = f"{name}-conn"
        print(f"  -- creating private endpoint for '{sub_resource}': {name}")
        run(
            [
                AZ, "network", "private-endpoint", "create",
                "--name", name,
                "--resource-group", rg,
                "--location", location,
                "--vnet-name", vnet,
                "--subnet", subnet,
                "--private-connection-resource-id", storage_id,
                "--group-id", sub_resource,
                "--connection-name", conn_name,
            ],
            dry_run,
        )


def main():
    parser = argparse.ArgumentParser(description="Create private endpoints for datalake storage accounts per SOP.")
    parser.add_argument("--dry-run", action="store_true", help="Print az commands without executing them.")
    args = parser.parse_args()

    if args.dry_run:
        print("*** DRY RUN - no changes will be made ***")

    failures = []
    for cfg in CONFIGS:
        try:
            process_config(cfg, args.dry_run)
        except Exception as e:
            print(f"  !! FAILED for {cfg['storage_account']}: {e}", file=sys.stderr)
            failures.append(cfg["storage_account"])

    print("\n=== Summary ===")
    if failures:
        print(f"Completed with failures: {', '.join(failures)}")
        sys.exit(1)
    else:
        print("All private endpoints processed successfully.")


if __name__ == "__main__":
    main()