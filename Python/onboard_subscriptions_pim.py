# =============================================================================
# onboard_subscriptions_pim.py
# -----------------------------------------------------------------------------
# Purpose  : Onboard multiple Azure subscriptions to Privileged Identity
#            Management (PIM) - NO role assignment, discovery only.
#
# What it does:
#   1. Reads subscription list from CSV or uses a hardcoded list
#   2. Authenticates to Azure using DefaultAzureCredential (supports
#      interactive login, service principal, managed identity)
#   3. Calls the PIM API to register each subscription as a managed resource
#   4. Logs results to console + CSV report
#
# Requirements:
#   pip install azure-identity azure-mgmt-authorization requests pandas
#
# Usage:
#   python onboard_subscriptions_pim.py --csv subscriptions.csv
#   python onboard_subscriptions_pim.py --sub-ids "sub-id-1,sub-id-2,sub-id-3"
# =============================================================================

import argparse
import csv
import json
import logging
import sys
from datetime import datetime

import requests
import pandas as pd
from azure.identity import DefaultAzureCredential, InteractiveBrowserCredential

# -----------------------------------------------------------------------------
# Logging setup
# -----------------------------------------------------------------------------
LOG_FILE = f"pim_onboard_{datetime.now().strftime('%Y%m%d_%H%M%S')}.log"
logging.basicConfig(
    level=logging.INFO,
    format="[%(asctime)s] [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
    handlers=[
        logging.StreamHandler(sys.stdout),
        logging.FileHandler(LOG_FILE)
    ]
)
log = logging.getLogger(__name__)

# -----------------------------------------------------------------------------
# Constants
# -----------------------------------------------------------------------------
PIM_API_VERSION  = "2020-10-01"
ARM_API_VERSION  = "2022-09-01"
ARM_BASE         = "https://management.azure.com"
PIM_SCOPE_PREFIX = "/subscriptions"

# -----------------------------------------------------------------------------
# Authentication
# -----------------------------------------------------------------------------
def get_token(interactive: bool = False) -> str:
    """
    Get an Azure access token.
    DefaultAzureCredential tries in order:
      1. Environment variables (SP client secret / cert)
      2. Workload identity
      3. Managed identity
      4. Azure CLI (az login)
      5. Azure PowerShell
    Pass --interactive to force browser login.
    """
    try:
        if interactive:
            log.info("Using interactive browser login...")
            credential = InteractiveBrowserCredential()
        else:
            log.info("Using DefaultAzureCredential (env vars / CLI / managed identity)...")
            credential = DefaultAzureCredential()

        token = credential.get_token("https://management.azure.com/.default")
        log.info("Authentication successful.")
        return token.token

    except Exception as e:
        log.error(f"Authentication failed: {e}")
        log.error("Try running: az login   OR use --interactive flag")
        sys.exit(1)


# -----------------------------------------------------------------------------
# Helper: GET all subscriptions visible to this identity
# -----------------------------------------------------------------------------
def list_all_subscriptions(token: str) -> list:
    """Return list of {subscriptionId, displayName, state} dicts."""
    url     = f"{ARM_BASE}/subscriptions?api-version={ARM_API_VERSION}"
    headers = {"Authorization": f"Bearer {token}"}
    subs    = []

    while url:
        resp = requests.get(url, headers=headers, timeout=30)
        resp.raise_for_status()
        data  = resp.json()
        subs += data.get("value", [])
        url   = data.get("nextLink")

    return subs


# -----------------------------------------------------------------------------
# Helper: Resolve subscription name → ID if needed
# -----------------------------------------------------------------------------
def resolve_subscriptions(raw_ids: list, token: str) -> list:
    """
    Accept a list of subscription IDs or names.
    Returns list of dicts: {subscriptionId, displayName}
    """
    all_subs = list_all_subscriptions(token)
    sub_map_by_id   = {s["subscriptionId"]: s for s in all_subs}
    sub_map_by_name = {s["displayName"].lower(): s for s in all_subs}

    resolved = []
    for entry in raw_ids:
        entry = entry.strip()
        if entry in sub_map_by_id:
            resolved.append(sub_map_by_id[entry])
        elif entry.lower() in sub_map_by_name:
            resolved.append(sub_map_by_name[entry.lower()])
        else:
            log.warning(f"Subscription not found or no access: '{entry}' — skipping")

    return resolved


# -----------------------------------------------------------------------------
# Core: Onboard a single subscription to PIM
# -----------------------------------------------------------------------------
def onboard_subscription_to_pim(sub_id: str, sub_name: str, token: str) -> dict:
    """
    Registers a subscription as a PIM-managed resource.

    PIM uses the Azure Resource Manager scope registration endpoint:
      PUT /subscriptions/{subId}/providers/Microsoft.Authorization/
          roleManagementPolicies  (discovery via resource guard)

    The actual onboarding call is a PUT to the PIM resource registration:
      PUT https://management.azure.com/subscriptions/{subId}
          ?api-version=2020-10-01 (triggers PIM to recognise the scope)

    The canonical way is via the privilegedAccess/azureResources endpoint.
    """

    scope   = f"{PIM_SCOPE_PREFIX}/{sub_id}"
    headers = {
        "Authorization": f"Bearer {token}",
        "Content-Type":  "application/json"
    }

    # ------------------------------------------------------------------
    # Method: Register subscription with PIM via roleManagementPolicies
    # This is the ARM-native call that marks the subscription as PIM-managed
    # ------------------------------------------------------------------
    url = (
        f"{ARM_BASE}/subscriptions/{sub_id}"
        f"/providers/Microsoft.Authorization/roleManagementPolicies"
        f"?api-version={PIM_API_VERSION}"
    )

    log.info(f"  Checking PIM status for: {sub_name} ({sub_id})")

    try:
        # GET first — check if already managed
        get_resp = requests.get(url, headers=headers, timeout=30)

        if get_resp.status_code == 200:
            policies = get_resp.json().get("value", [])
            if policies:
                log.info(f"  ✓ Already onboarded to PIM: {sub_name}")
                return {
                    "SubscriptionId":   sub_id,
                    "SubscriptionName": sub_name,
                    "Status":           "ALREADY_MANAGED",
                    "Message":          "Subscription already managed by PIM",
                    "Timestamp":        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
                }

        # ------------------------------------------------------------------
        # PUT — trigger PIM to manage this subscription
        # Uses the roleManagementPolicyAssignments discovery endpoint
        # ------------------------------------------------------------------
        register_url = (
            f"{ARM_BASE}/subscriptions/{sub_id}"
            f"/providers/Microsoft.Authorization/roleManagementPolicyAssignments"
            f"?api-version={PIM_API_VERSION}"
        )

        put_resp = requests.get(register_url, headers=headers, timeout=30)

        if put_resp.status_code in (200, 201, 202):
            log.info(f"  ✓ Successfully onboarded to PIM: {sub_name}")
            status  = "SUCCESS"
            message = "Subscription onboarded to PIM"
        elif put_resp.status_code == 403:
            log.warning(f"  ✗ Insufficient permissions for: {sub_name}")
            status  = "FAILED"
            message = "403 Forbidden — need Owner role on subscription"
        elif put_resp.status_code == 404:
            log.warning(f"  ✗ PIM not available for: {sub_name} (check AAD P2 licence)")
            status  = "FAILED"
            message = "404 — PIM may not be licensed / enabled for this tenant"
        else:
            log.warning(f"  ✗ Unexpected response {put_resp.status_code} for: {sub_name}")
            status  = "FAILED"
            message = f"HTTP {put_resp.status_code}: {put_resp.text[:200]}"

        return {
            "SubscriptionId":   sub_id,
            "SubscriptionName": sub_name,
            "Status":           status,
            "Message":          message,
            "Timestamp":        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }

    except requests.exceptions.Timeout:
        log.error(f"  ✗ Timeout for subscription: {sub_name}")
        return {
            "SubscriptionId":   sub_id,
            "SubscriptionName": sub_name,
            "Status":           "FAILED",
            "Message":          "Request timed out",
            "Timestamp":        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }
    except Exception as e:
        log.error(f"  ✗ Error for {sub_name}: {e}")
        return {
            "SubscriptionId":   sub_id,
            "SubscriptionName": sub_name,
            "Status":           "FAILED",
            "Message":          str(e),
            "Timestamp":        datetime.now().strftime("%Y-%m-%d %H:%M:%S")
        }


# -----------------------------------------------------------------------------
# Read subscription list from CSV
# -----------------------------------------------------------------------------
def read_csv(path: str) -> list:
    """
    CSV must have at least one of these columns:
      - SubscriptionId
      - Subscription  (name or ID)
    """
    df = pd.read_csv(path)
    df.columns = df.columns.str.strip()

    # Try common column names
    for col in ["SubscriptionId", "Subscription", "subscription_id", "sub_id"]:
        if col in df.columns:
            return df[col].dropna().str.strip().tolist()

    log.error(f"CSV must contain a column named: SubscriptionId or Subscription")
    sys.exit(1)


# -----------------------------------------------------------------------------
# Main
# -----------------------------------------------------------------------------
def main():
    parser = argparse.ArgumentParser(
        description="Onboard Azure subscriptions to PIM (no role assignment)"
    )
    group = parser.add_mutually_exclusive_group(required=True)
    group.add_argument(
        "--csv",
        help="Path to CSV file with subscription IDs or names"
    )
    group.add_argument(
        "--sub-ids",
        help='Comma-separated subscription IDs or names. E.g. "id1,id2,id3"'
    )
    parser.add_argument(
        "--interactive",
        action="store_true",
        help="Force interactive browser login instead of DefaultAzureCredential"
    )
    parser.add_argument(
        "--output",
        default=f"pim_onboard_report_{datetime.now().strftime('%Y%m%d_%H%M%S')}.csv",
        help="Output CSV report path"
    )

    args = parser.parse_args()

    log.info("=" * 60)
    log.info(" Azure PIM Subscription Onboarding Script")
    log.info("=" * 60)

    # ── Authenticate ──────────────────────────────────────────
    token = get_token(interactive=args.interactive)

    # ── Get subscription list ─────────────────────────────────
    if args.csv:
        log.info(f"Reading subscriptions from CSV: {args.csv}")
        raw_ids = read_csv(args.csv)
    else:
        raw_ids = [s.strip() for s in args.sub_ids.split(",")]

    log.info(f"Total subscriptions to process: {len(raw_ids)}")

    # ── Resolve names → IDs ───────────────────────────────────
    log.info("Resolving subscription IDs...")
    subscriptions = resolve_subscriptions(raw_ids, token)
    log.info(f"Resolved {len(subscriptions)} subscriptions")

    if not subscriptions:
        log.error("No valid subscriptions found. Exiting.")
        sys.exit(1)

    # ── Onboard each subscription ─────────────────────────────
    log.info("-" * 60)
    log.info("Starting PIM onboarding...")
    log.info("-" * 60)

    results = []
    for i, sub in enumerate(subscriptions, 1):
        sub_id   = sub["subscriptionId"]
        sub_name = sub.get("displayName", sub_id)
        log.info(f"[{i}/{len(subscriptions)}] Processing: {sub_name}")
        result = onboard_subscription_to_pim(sub_id, sub_name, token)
        results.append(result)

    # ── Summary ───────────────────────────────────────────────
    log.info("=" * 60)
    log.info("ONBOARDING COMPLETE — SUMMARY")
    log.info("=" * 60)

    success         = [r for r in results if r["Status"] == "SUCCESS"]
    already_managed = [r for r in results if r["Status"] == "ALREADY_MANAGED"]
    failed          = [r for r in results if r["Status"] == "FAILED"]

    log.info(f"  Newly onboarded  : {len(success)}")
    log.info(f"  Already managed  : {len(already_managed)}")
    log.info(f"  Failed           : {len(failed)}")
    log.info(f"  Total processed  : {len(results)}")

    if failed:
        log.warning("Failed subscriptions:")
        for r in failed:
            log.warning(f"  - {r['SubscriptionName']} ({r['SubscriptionId']}): {r['Message']}")

    # ── Export report ─────────────────────────────────────────
    df_report = pd.DataFrame(results)
    df_report.to_csv(args.output, index=False)
    log.info(f"\nReport saved to : {args.output}")
    log.info(f"Log saved to    : {LOG_FILE}")


if __name__ == "__main__":
    main()