#!/usr/bin/env python3
"""
patch_compliance_report.py

Cross-subscription Azure VM patch compliance report.

What it does
------------
1. Enumerates every subscription the caller's identity can see.
2. Runs Azure Resource Graph (ARG) queries across ALL of them in one call
   (paginated) to collect:
       VM Name, Subscription, Resource Group, OS Type, Power State,
       Patch Mode, Image Publisher, Image Offer
   for every Azure VM, plus Azure Arc-enabled servers (Microsoft.HybridCompute/machines)
   for machines onboarded via Arc (unsupported-image / non-Azure servers).
3. Runs two more ARG queries against Azure Update Manager's own log tables
   (patchassessmentresources / patchinstallationresources) to work out,
   per machine, whether it is actually being patched by Azure Update
   Manager (AUM), unsupported, or has no data.
4. Merges everything and writes a formatted Excel workbook with a per-VM
   sheet and a summary sheet.

Auth
----
Uses DefaultAzureCredential, so it works unmodified from:
  - Azure CLI (`az login`) on your workstation
  - Cloud Shell
  - A Managed Identity if run from an Azure Automation Account / Function
  - A Service Principal via env vars (AZURE_CLIENT_ID/SECRET/TENANT_ID)

The identity needs, at minimum, Reader on every subscription you want
included (Resource Graph respects RBAC — you only ever see what the
identity has Reader on).

Install
-------
    pip install azure-identity azure-mgmt-resourcegraph azure-mgmt-subscription \
                 pandas openpyxl --break-system-packages

Run
---
    python patch_compliance_report.py
    python patch_compliance_report.py --output MyReport.xlsx
    python patch_compliance_report.py --subscriptions <sub-id-1> <sub-id-2>   # limit scope
    python patch_compliance_report.py --mock --output sample_report.xlsx     # no Azure calls,
                                                                              # generates a sample
                                                                              # report to preview
                                                                              # the format/columns
    python patch_compliance_report.py --unsupported-only                    # fast path: only fetch
                                                                              # the non-compliant list
                                                                              # (unsupported_vms_action_list.csv)
                                                                              # for feeding into
                                                                              # remediate_unsupported_vms.ps1

Every run also writes unsupported_vms_action_list.csv (override with --action-csv) —
this is the "which VMs are non-supportive" list, one row per non-compliant machine,
each already tagged with a RecommendedAction.

Schedule
--------
Wire this into an Azure Automation runbook (system-assigned managed identity,
Reader at the management-group level) or an Azure Function on a Timer trigger
for a recurring report; drop the .xlsx into a storage account / email it out.
"""

import argparse
import sys
from datetime import datetime, timezone

# ---------------------------------------------------------------------------
# KQL queries
# ---------------------------------------------------------------------------

# 1. Azure VM inventory
Q_VM_INVENTORY = """
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| extend props = properties
| project
    ResourceId = tolower(id),
    VMName = name,
    SubscriptionId = subscriptionId,
    ResourceGroup = resourceGroup,
    OSType = tostring(props.storageProfile.osDisk.osType),
    PowerState = tostring(props.extended.instanceView.powerState.code),
    PatchModeWindows = tostring(props.osProfile.windowsConfiguration.patchSettings.patchMode),
    PatchModeLinux = tostring(props.osProfile.linuxConfiguration.patchSettings.patchMode),
    ImagePublisher = tostring(props.storageProfile.imageReference.publisher),
    ImageOffer = tostring(props.storageProfile.imageReference.offer),
    ImageSku = tostring(props.storageProfile.imageReference.sku),
    ManagementType = "Azure VM"
| extend PatchMode = iff(isnotempty(PatchModeWindows), PatchModeWindows, PatchModeLinux)
| project-away PatchModeWindows, PatchModeLinux
"""

# 2. Azure Arc-enabled servers (covers "unsupported image -> onboarded via Arc"
#    and any non-Azure server pulled into the same estate)
Q_ARC_INVENTORY = """
Resources
| where type =~ 'microsoft.hybridcompute/machines'
| project
    ResourceId = tolower(id),
    VMName = name,
    SubscriptionId = subscriptionId,
    ResourceGroup = resourceGroup,
    OSType = tostring(properties.osName),
    PowerState = tostring(properties.status),
    PatchMode = tostring(properties.osProfile.patchSettings.patchMode),
    ImagePublisher = "N/A (Arc-enabled server)",
    ImageOffer = "N/A (Arc-enabled server)",
    ImageSku = tostring(properties.osSku),
    ManagementType = "Azure Arc"
"""

# 3. Latest AUM patch-assessment result per machine (Supported / Unsupported / etc.)
Q_ASSESSMENT = """
patchassessmentresources
| where type !has 'softwarepatches'
| extend ResourceId = tolower(tostring(split(id, '/patchAssessmentResults')[0]))
| extend prop = parse_json(properties)
| extend SupportState = tostring(prop.configurationStatus.vmGuestPatchReadiness.detectedVMGuestPatchSupportState)
| extend LastAssessed = todatetime(prop.lastModifiedDateTime)
| summarize LastAssessed = arg_max(LastAssessed, SupportState) by ResourceId
"""

# 4. Latest AUM patch-installation result per machine (Succeeded / Failed / etc.)
Q_INSTALLATION = """
patchinstallationresources
| where type !has 'softwarepatches'
| extend ResourceId = tolower(tostring(split(id, '/patchInstallationResults')[0]))
| extend prop = parse_json(properties)
| extend InstallStatus = tostring(prop.status)
| extend LastInstalled = todatetime(prop.lastModifiedDateTime)
| summarize LastInstalled = arg_max(LastInstalled, InstallStatus) by ResourceId
"""

REPORT_COLUMNS = [
    "ResourceId",
    "VMName",
    "SubscriptionName",
    "SubscriptionId",
    "ResourceGroup",
    "OSType",
    "PowerState",
    "PatchMode",
    "ImagePublisher",
    "ImageOffer",
    "PatchedByAUM",
    "AUMSupportState",
    "LastInstallStatus",
    "LastInstalled",
    "ManagementType",
    "RecommendedAction",
]

# Columns handed to the remediation script (remediate_unsupported_vms.ps1) —
# it only needs enough to target the right machine and pick a script.
ACTION_LIST_COLUMNS = [
    "ResourceId", "VMName", "SubscriptionId", "ResourceGroup",
    "OSType", "ManagementType", "PatchedByAUM", "RecommendedAction",
]


# ---------------------------------------------------------------------------
# Azure calls
# ---------------------------------------------------------------------------

def get_all_subscriptions(credential, explicit_subs=None):
    from azure.mgmt.subscription import SubscriptionClient

    if explicit_subs:
        return explicit_subs

    sub_client = SubscriptionClient(credential)
    subs = []
    for s in sub_client.subscriptions.list():
        if s.state == "Enabled":
            subs.append((s.subscription_id, s.display_name))
    if not subs:
        raise RuntimeError(
            "No enabled subscriptions visible to this identity. "
            "Check that it has at least Reader on the target subscriptions."
        )
    return subs


def run_arg_query(client, query, subscription_ids):
    """Run one KQL query across all given subscriptions, paging through
    Resource Graph's row cap (default page size is 1000 rows)."""
    from azure.mgmt.resourcegraph.models import QueryRequest, QueryRequestOptions

    rows = []
    skip_token = None
    # ARG accepts up to 1000 subscription IDs per request; chunk defensively.
    sub_chunks = [subscription_ids[i:i + 1000] for i in range(0, len(subscription_ids), 1000)] or [[]]

    for chunk in sub_chunks:
        skip_token = None
        while True:
            options = QueryRequestOptions(skip_token=skip_token, top=1000)
            request = QueryRequest(subscriptions=chunk, query=query, options=options)
            response = client.resources(request)
            data = response.data or []
            rows.extend(data)
            skip_token = getattr(response, "skip_token", None)
            if not skip_token:
                break
    return rows


def collect_data(subscription_ids):
    from azure.identity import DefaultAzureCredential
    from azure.mgmt.resourcegraph import ResourceGraphClient

    credential = DefaultAzureCredential()
    client = ResourceGraphClient(credential)

    print(f"Querying Resource Graph across {len(subscription_ids)} subscription(s)...", file=sys.stderr)
    vm_rows = run_arg_query(client, Q_VM_INVENTORY, subscription_ids)
    arc_rows = run_arg_query(client, Q_ARC_INVENTORY, subscription_ids)
    assessment_rows = run_arg_query(client, Q_ASSESSMENT, subscription_ids)
    install_rows = run_arg_query(client, Q_INSTALLATION, subscription_ids)

    return vm_rows + arc_rows, assessment_rows, install_rows


# ---------------------------------------------------------------------------
# Mock data (for --mock / offline preview of the report format)
# ---------------------------------------------------------------------------

def mock_data():
    now = datetime.now(timezone.utc).isoformat()
    inventory = [
        {"ResourceId": "/subscriptions/sub-1/.../vm-web01", "VMName": "vm-web01", "SubscriptionId": "sub-1",
         "ResourceGroup": "rg-prod-web", "OSType": "Windows", "PowerState": "PowerState/running",
         "PatchMode": "AutomaticByPlatform", "ImagePublisher": "MicrosoftWindowsServer",
         "ImageOffer": "WindowsServer", "ImageSku": "2022-datacenter", "ManagementType": "Azure VM"},
        {"ResourceId": "/subscriptions/sub-1/.../vm-legacy02", "VMName": "vm-legacy02", "SubscriptionId": "sub-1",
         "ResourceGroup": "rg-prod-app", "OSType": "Windows", "PowerState": "PowerState/running",
         "PatchMode": "AutomaticByPlatform", "ImagePublisher": "Contoso",
         "ImageOffer": "custom-golden-image", "ImageSku": "v3", "ManagementType": "Azure VM"},
        {"ResourceId": "/subscriptions/sub-2/.../vm-db01", "VMName": "vm-db01", "SubscriptionId": "sub-2",
         "ResourceGroup": "rg-prod-data", "OSType": "Linux", "PowerState": "PowerState/running",
         "PatchMode": "ImageDefault", "ImagePublisher": "RedHat", "ImageOffer": "RHEL",
         "ImageSku": "8_6", "ManagementType": "Azure VM"},
        {"ResourceId": "/subscriptions/sub-2/.../arc-onprem03", "VMName": "arc-onprem03", "SubscriptionId": "sub-2",
         "ResourceGroup": "rg-hybrid", "OSType": "windows", "PowerState": "Connected",
         "PatchMode": "AutomaticByPlatform", "ImagePublisher": "N/A (Arc-enabled server)",
         "ImageOffer": "N/A (Arc-enabled server)", "ImageSku": "2019", "ManagementType": "Azure Arc"},
    ]
    assessment = [
        {"ResourceId": "/subscriptions/sub-1/.../vm-web01", "SupportState": "Supported", "LastAssessed": now},
        {"ResourceId": "/subscriptions/sub-1/.../vm-legacy02", "SupportState": "Unsupported", "LastAssessed": now},
        {"ResourceId": "/subscriptions/sub-2/.../vm-db01", "SupportState": "Supported", "LastAssessed": now},
    ]
    installation = [
        {"ResourceId": "/subscriptions/sub-1/.../vm-web01", "InstallStatus": "Succeeded", "LastInstalled": now},
        {"ResourceId": "/subscriptions/sub-2/.../vm-db01", "InstallStatus": "Failed", "LastInstalled": now},
    ]
    return inventory, assessment, installation


# ---------------------------------------------------------------------------
# Merge + classify
# ---------------------------------------------------------------------------

def build_report(inventory_rows, assessment_rows, install_rows, sub_name_lookup):
    import pandas as pd

    inv = pd.DataFrame(inventory_rows)
    if inv.empty:
        return pd.DataFrame(columns=REPORT_COLUMNS)

    inv["ResourceId"] = inv["ResourceId"].str.lower()

    assess = pd.DataFrame(assessment_rows)
    install = pd.DataFrame(install_rows)
    if not assess.empty:
        assess["ResourceId"] = assess["ResourceId"].str.lower()
    if not install.empty:
        install["ResourceId"] = install["ResourceId"].str.lower()

    df = inv.merge(assess, on="ResourceId", how="left") if not assess.empty else inv.assign(SupportState=None, LastAssessed=None)
    df = df.merge(install, on="ResourceId", how="left") if not install.empty else df.assign(InstallStatus=None, LastInstalled=None)

    def classify(row):
        support = row.get("SupportState")
        status = row.get("InstallStatus")
        if support == "Unsupported":
            return "No - unsupported image"
        if status == "Succeeded":
            return "Yes"
        if status in ("Failed", "InProgress", "NotStarted", "CompletedWithWarnings"):
            return "No - attempted, not succeeded"
        if row.get("PatchMode") in ("Manual",):
            return "No - patch mode is Manual"
        return "No data (never assessed/installed by AUM)"

    df["PatchedByAUM"] = df.apply(classify, axis=1)
    df["SubscriptionName"] = df["SubscriptionId"].map(sub_name_lookup).fillna(df["SubscriptionId"])
    df = df.rename(columns={"SupportState": "AUMSupportState", "InstallStatus": "LastInstallStatus"})

    def recommend(row):
        status = row["PatchedByAUM"]
        os_type = str(row.get("OSType") or "").lower()
        mgmt = row.get("ManagementType")

        if status == "Yes":
            return "None - compliant"
        if status == "No - unsupported image":
            if "win" in os_type:
                return "Run Command: enable OS-level Windows Update (remediate_unsupported_vms.ps1 -Mode Windows)"
            if "linux" in os_type:
                return "Run Command: enable OS-level auto-update (remediate_unsupported_vms.ps1 -Mode Linux)"
            return "Confirm OS type, then run Command to enable native OS update service"
        if status == "No - patch mode is Manual":
            return "Set Patch Mode to AutomaticByPlatform (or confirm Manual is intentional and track separately)"
        if status == "No - attempted, not succeeded":
            return "Review failure in Log Analytics (patchinstallationresources.errorDetails); retry installation"
        if mgmt == "Azure Arc":
            return "Re-run on-demand assessment on the Arc machine; verify Connected Machine agent + AUM extension are healthy"
        # "No data (never assessed/installed by AUM)"
        return "Trigger on-demand assessment (az vm assess-patches) to populate AUM support state, then re-classify"

    df["RecommendedAction"] = df.apply(recommend, axis=1)

    for col in REPORT_COLUMNS:
        if col not in df.columns:
            df[col] = None

    return df[REPORT_COLUMNS].sort_values(["SubscriptionName", "ResourceGroup", "VMName"])


# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------

def write_excel(df, output_path):
    import pandas as pd
    from openpyxl.styles import Font, PatternFill, Alignment
    from openpyxl.utils import get_column_letter

    action_df = df[df["PatchedByAUM"] != "Yes"].copy()

    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Patch Compliance", index=False)
        action_df.to_excel(writer, sheet_name="Action Needed", index=False)

        summary_rows = [
            ("Total machines", len(df)),
            ("Azure VMs", int((df["ManagementType"] == "Azure VM").sum())),
            ("Azure Arc-enabled servers", int((df["ManagementType"] == "Azure Arc").sum())),
            ("Patched by AUM (Yes)", int((df["PatchedByAUM"] == "Yes").sum())),
            ("Unsupported image", int((df["PatchedByAUM"] == "No - unsupported image").sum())),
            ("Attempted, not succeeded", int((df["PatchedByAUM"] == "No - attempted, not succeeded").sum())),
            ("Manual patch mode", int((df["PatchedByAUM"] == "No - patch mode is Manual").sum())),
            ("No AUM data at all", int((df["PatchedByAUM"] == "No data (never assessed/installed by AUM)").sum())),
            ("Report generated (UTC)", datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M")),
        ]
        pd.DataFrame(summary_rows, columns=["Metric", "Value"]).to_excel(
            writer, sheet_name="Summary", index=False
        )

        wb = writer.book
        header_fill = PatternFill(start_color="2F5496", end_color="2F5496", fill_type="solid")
        header_font = Font(color="FFFFFF", bold=True)

        for sheet_name in ("Patch Compliance", "Action Needed", "Summary"):
            ws = wb[sheet_name]
            for cell in ws[1]:
                cell.fill = header_fill
                cell.font = header_font
                cell.alignment = Alignment(vertical="center")
            ws.freeze_panes = "A2"
            ws.auto_filter.ref = ws.dimensions
            for i, col in enumerate(ws.columns, start=1):
                max_len = max((len(str(c.value)) if c.value is not None else 0) for c in col)
                ws.column_dimensions[get_column_letter(i)].width = min(max(max_len + 2, 12), 45)

    print(f"Report written to {output_path}", file=sys.stderr)
    return action_df


def write_action_csv(action_df, csv_path):
    action_df[ACTION_LIST_COLUMNS].to_csv(csv_path, index=False)
    print(f"Action list ({len(action_df)} non-compliant machine(s)) written to {csv_path}", file=sys.stderr)


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--output", default="Azure_Patch_Compliance_Report.xlsx", help="Output .xlsx path")
    parser.add_argument("--subscriptions", nargs="*", default=None,
                         help="Limit to specific subscription IDs (default: every subscription the identity can see)")
    parser.add_argument("--mock", action="store_true", help="Skip Azure calls; generate a sample report to preview the format")
    parser.add_argument("--unsupported-only", action="store_true",
                         help="Fast path: skip the full workbook and just write the action-needed CSV "
                              "(feed straight into remediate_unsupported_vms.ps1)")
    parser.add_argument("--action-csv", default="unsupported_vms_action_list.csv",
                         help="Path for the non-compliant/action-needed CSV (always written alongside the workbook)")
    args = parser.parse_args()

    if args.mock:
        inventory_rows, assessment_rows, install_rows = mock_data()
        sub_name_lookup = {"sub-1": "Contoso-Prod", "sub-2": "Contoso-Data"}
    else:
        from azure.identity import DefaultAzureCredential

        credential = DefaultAzureCredential()
        subs = get_all_subscriptions(credential, args.subscriptions)
        if isinstance(subs[0], tuple):
            sub_ids = [s[0] for s in subs]
            sub_name_lookup = dict(subs)
        else:
            sub_ids = subs
            sub_name_lookup = {}
        inventory_rows, assessment_rows, install_rows = collect_data(sub_ids)

    df = build_report(inventory_rows, assessment_rows, install_rows, sub_name_lookup)

    if args.unsupported_only:
        action_df = df[df["PatchedByAUM"] != "Yes"].copy()
        write_action_csv(action_df, args.action_csv)
    else:
        action_df = write_excel(df, args.output)
        write_action_csv(action_df, args.action_csv)


if __name__ == "__main__":
    main()
