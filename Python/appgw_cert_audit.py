"""
Application Gateway Certificate Audit Script
==============================================
Scans ALL Azure subscriptions in the tenant for Application Gateways and
extracts complete certificate details from BOTH sources:
  1. Key Vault-linked certificates (via SSL certificate KV reference)
  2. Directly uploaded certificates (PFX uploaded to App Gateway, public cert only)

Outputs a single Excel report with every available field.

AUTHENTICATION
---------------
Uses DefaultAzureCredential, which tries (in order):
  1. Environment variables (AZURE_CLIENT_ID, AZURE_CLIENT_SECRET, AZURE_TENANT_ID)
  2. Managed Identity (if running on an Azure VM/Automation/Function)
  3. Azure CLI login (az login) - easiest for interactive/manual runs

REQUIRED PERMISSIONS
---------------------
  - Reader role at Tenant Root Group (or each subscription) to enumerate
    subscriptions and App Gateways
  - Key Vault: "Certificate User" / "Get" data-plane permission on each Key
    Vault referenced by App Gateway SSL certs (for KV-linked certs).
    Without this, the script still reports KV name/cert name but skips
    issuer/expiry/SAN details for that specific cert and flags it as
    "Access Denied".

USAGE
------
    az login --use-device-code      # or other login method
    python appgw_cert_audit.py

Output: appgw_certificate_audit_<timestamp>.xlsx
"""

import base64
import datetime
import json
import sys
import traceback
from dataclasses import dataclass, field, asdict
from typing import Optional

from azure.identity import DefaultAzureCredential
from azure.mgmt.subscription import SubscriptionClient
from azure.mgmt.network import NetworkManagementClient
from azure.keyvault.certificates import CertificateClient
from azure.core.exceptions import HttpResponseError, ResourceNotFoundError
from cryptography import x509
from cryptography.hazmat.backends import default_backend

import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter


# ──────────────────────────────────────────────────────────────────────────
# Data model — every field we attempt to populate per certificate
# ──────────────────────────────────────────────────────────────────────────
@dataclass
class CertRecord:
    subscription_id: str = ""
    subscription_name: str = ""
    resource_group: str = ""
    application_gateway_name: str = ""
    appgw_location: str = ""
    appgw_sku: str = ""
    appgw_provisioning_state: str = ""
    environment_tag: str = ""
    application_name_tag: str = ""
    owner_name_tag: str = ""
    owner_email_tag: str = ""
    cost_center_tag: str = ""
    all_tags_raw: str = ""
    cert_listener_name: str = ""           # name of the SSL cert object on the gateway
    cert_source: str = ""                  # "KeyVault" or "Uploaded"
    key_vault_name: str = ""
    key_vault_secret_id: str = ""
    common_name: str = ""
    subject_full: str = ""
    issuer: str = ""
    san_dns_names: str = ""                # semicolon separated
    serial_number: str = ""
    thumbprint: str = ""
    signature_algorithm: str = ""
    key_size: str = ""
    not_before: str = ""
    not_after: str = ""
    days_until_expiry: Optional[int] = None
    expiry_status: str = ""                # Expired / Critical / Warning / OK
    cert_version_id: str = ""              # KV version id, if applicable
    cert_enabled: str = ""                 # KV cert enabled flag
    associated_listeners: str = ""         # which HTTPS listeners use this cert
    access_notes: str = ""                 # errors / access denied / etc


# ──────────────────────────────────────────────────────────────────────────
# Helpers
# ──────────────────────────────────────────────────────────────────────────
def classify_expiry(days_left: Optional[int]) -> str:
    if days_left is None:
        return "Unknown"
    if days_left < 0:
        return "EXPIRED"
    if days_left <= 15:
        return "CRITICAL (<=15 days)"
    if days_left <= 30:
        return "WARNING (<=30 days)"
    if days_left <= 60:
        return "WATCH (<=60 days)"
    return "OK"


def parse_x509_pem_or_der(cert_bytes: bytes):
    """Try DER first (KV/AppGW usually store DER), fall back to PEM."""
    try:
        return x509.load_der_x509_certificate(cert_bytes, default_backend())
    except Exception:
        return x509.load_pem_x509_certificate(cert_bytes, default_backend())


def extract_cert_fields(record: CertRecord, cert_obj: x509.Certificate):
    try:
        cn_attrs = cert_obj.subject.get_attributes_for_oid(x509.NameOID.COMMON_NAME)
        record.common_name = cn_attrs[0].value if cn_attrs else ""
    except Exception:
        pass

    record.subject_full = cert_obj.subject.rfc4514_string()
    record.issuer = cert_obj.issuer.rfc4514_string()
    record.serial_number = format(cert_obj.serial_number, "x").upper()
    record.signature_algorithm = cert_obj.signature_algorithm_oid._name

    try:
        pub_key = cert_obj.public_key()
        record.key_size = str(pub_key.key_size)
    except Exception:
        record.key_size = "N/A (non-RSA/EC or unavailable)"

    not_before = cert_obj.not_valid_before_utc if hasattr(cert_obj, "not_valid_before_utc") else cert_obj.not_valid_before
    not_after = cert_obj.not_valid_after_utc if hasattr(cert_obj, "not_valid_after_utc") else cert_obj.not_valid_after
    record.not_before = not_before.strftime("%Y-%m-%d %H:%M:%S UTC")
    record.not_after = not_after.strftime("%Y-%m-%d %H:%M:%S UTC")

    now = datetime.datetime.now(datetime.timezone.utc) if not_after.tzinfo else datetime.datetime.utcnow()
    days_left = (not_after - now).days
    record.days_until_expiry = days_left
    record.expiry_status = classify_expiry(days_left)

    try:
        thumb = cert_obj.fingerprint(cert_obj.signature_hash_algorithm)
        record.thumbprint = thumb.hex().upper()
    except Exception:
        pass

    try:
        san_ext = cert_obj.extensions.get_extension_for_class(x509.SubjectAlternativeName)
        dns_names = san_ext.value.get_values_for_type(x509.DNSName)
        record.san_dns_names = "; ".join(dns_names)
    except x509.ExtensionNotFound:
        record.san_dns_names = "(none found)"
    except Exception as e:
        record.san_dns_names = f"(error reading SAN: {e})"


# ──────────────────────────────────────────────────────────────────────────
# Main audit logic
# ──────────────────────────────────────────────────────────────────────────
def run_audit():
    print("Authenticating with DefaultAzureCredential ...")
    credential = DefaultAzureCredential()

    sub_client = SubscriptionClient(credential)
    subscriptions = list(sub_client.subscriptions.list())
    print(f"Found {len(subscriptions)} subscription(s) in tenant.\n")

    all_records: list[CertRecord] = []
    kv_client_cache: dict[str, CertificateClient] = {}

    for sub in subscriptions:
        sub_id = sub.subscription_id
        sub_name = sub.display_name
        print(f"=== Subscription: {sub_name} ({sub_id}) ===")

        try:
            net_client = NetworkManagementClient(credential, sub_id)
        except Exception as e:
            print(f"  [SKIP] Could not create NetworkManagementClient: {e}")
            continue

        try:
            gateways = list(net_client.application_gateways.list_all())
        except HttpResponseError as e:
            print(f"  [SKIP] No access / error listing App Gateways: {e.message}")
            continue
        except Exception as e:
            print(f"  [SKIP] Unexpected error: {e}")
            continue

        if not gateways:
            print("  No Application Gateways found in this subscription.\n")
            continue

        for gw in gateways:
            rg_name = gw.id.split("/resourceGroups/")[1].split("/")[0]
            print(f"  -> App Gateway: {gw.name}  (RG: {rg_name})")

            tags = gw.tags or {}

            base = CertRecord(
                subscription_id=sub_id,
                subscription_name=sub_name,
                resource_group=rg_name,
                application_gateway_name=gw.name,
                appgw_location=gw.location,
                appgw_sku=f"{gw.sku.name} (capacity={gw.sku.capacity})" if gw.sku else "",
                appgw_provisioning_state=gw.provisioning_state or "",
                environment_tag=tags.get("Environment", tags.get("environment", "")),
                application_name_tag=tags.get("ApplicationName", tags.get("Application", tags.get("AppName", ""))),
                owner_name_tag=tags.get("Owner", tags.get("OwnerName", "")),
                owner_email_tag=tags.get("OwnerEmail", tags.get("ContactEmail", tags.get("Email", ""))),
                cost_center_tag=tags.get("CostCenter", tags.get("Costcenter", "")),
                all_tags_raw=json.dumps(tags, ensure_ascii=False) if tags else "",
            )

            # Map listener -> http listener -> ssl cert, to know which listeners use which cert
            listener_map: dict[str, list[str]] = {}
            try:
                for hl in (gw.http_listeners or []):
                    if hl.ssl_certificate and hl.ssl_certificate.id:
                        cert_id = hl.ssl_certificate.id
                        listener_map.setdefault(cert_id, []).append(hl.name)
            except Exception:
                pass

            ssl_certs = gw.ssl_certificates or []
            if not ssl_certs:
                print("     (no SSL certificates configured on this gateway)")
                continue

            for ssl_cert in ssl_certs:
                rec = CertRecord(**asdict(base))
                rec.cert_listener_name = ssl_cert.name
                rec.associated_listeners = "; ".join(listener_map.get(ssl_cert.id, [])) or "(not bound to any listener)"

                key_vault_secret_id = getattr(ssl_cert, "key_vault_secret_id", None)

                if key_vault_secret_id:
                    # ── KEY VAULT-LINKED CERTIFICATE ─────────────────────
                    rec.cert_source = "KeyVault"
                    rec.key_vault_secret_id = key_vault_secret_id
                    try:
                        vault_url = key_vault_secret_id.split("/secrets/")[0]
                        rec.key_vault_name = vault_url.split("https://")[1].split(".")[0]
                    except Exception:
                        rec.key_vault_name = "(could not parse)"

                    try:
                        secret_name = key_vault_secret_id.split("/secrets/")[1].split("/")[0]
                    except Exception:
                        secret_name = None

                    if secret_name:
                        try:
                            if vault_url not in kv_client_cache:
                                kv_client_cache[vault_url] = CertificateClient(vault_url=vault_url, credential=credential)
                            kv_cert_client = kv_client_cache[vault_url]

                            kv_cert = kv_cert_client.get_certificate(secret_name)
                            rec.cert_version_id = kv_cert.properties.version or ""
                            rec.cert_enabled = str(kv_cert.properties.enabled)

                            if kv_cert.cer:
                                cert_obj = x509.load_der_x509_certificate(kv_cert.cer, default_backend())
                                extract_cert_fields(rec, cert_obj)
                            else:
                                rec.access_notes = "KV cert object had no .cer payload"

                        except ResourceNotFoundError:
                            rec.access_notes = "Certificate not found in Key Vault (may have been deleted/renamed)"
                        except HttpResponseError as e:
                            if e.status_code == 403:
                                rec.access_notes = "ACCESS DENIED to Key Vault data plane (need Certificate User / Get permission)"
                            else:
                                rec.access_notes = f"Key Vault HTTP error: {e.message}"
                        except Exception as e:
                            rec.access_notes = f"Unexpected error reading KV cert: {e}"
                    else:
                        rec.access_notes = "Could not parse secret name from Key Vault Secret ID"

                else:
                    # ── DIRECTLY UPLOADED CERTIFICATE ────────────────────
                    rec.cert_source = "Uploaded"
                    public_cert_data = getattr(ssl_cert, "public_cert_data", None)
                    if public_cert_data:
                        try:
                            cert_bytes = base64.b64decode(public_cert_data)
                            cert_obj = parse_x509_pem_or_der(cert_bytes)
                            extract_cert_fields(rec, cert_obj)
                        except Exception as e:
                            rec.access_notes = f"Could not parse uploaded public cert: {e}"
                    else:
                        rec.access_notes = "No public_cert_data returned by ARM (private key only, or API hid public data)"

                all_records.append(rec)
                status_flag = rec.expiry_status or "N/A"
                print(f"     - Cert '{rec.cert_listener_name}' [{rec.cert_source}] CN={rec.common_name or '?'} "
                      f"Expiry={rec.not_after or '?'} Status={status_flag}")

        print()

    return all_records


# ──────────────────────────────────────────────────────────────────────────
# Excel export
# ──────────────────────────────────────────────────────────────────────────
COLUMN_ORDER = [
    "subscription_name", "subscription_id", "resource_group",
    "application_gateway_name", "appgw_location", "appgw_sku", "appgw_provisioning_state",
    "environment_tag", "application_name_tag", "owner_name_tag", "owner_email_tag", "cost_center_tag",
    "cert_listener_name", "cert_source", "associated_listeners",
    "common_name", "san_dns_names", "issuer", "subject_full",
    "not_before", "not_after", "days_until_expiry", "expiry_status",
    "serial_number", "thumbprint", "signature_algorithm", "key_size",
    "key_vault_name", "key_vault_secret_id", "cert_version_id", "cert_enabled",
    "all_tags_raw", "access_notes",
]

HEADER_LABELS = {
    "subscription_name": "Subscription Name",
    "subscription_id": "Subscription ID",
    "resource_group": "Resource Group",
    "application_gateway_name": "App Gateway Name",
    "appgw_location": "Region",
    "appgw_sku": "SKU",
    "appgw_provisioning_state": "Provisioning State",
    "environment_tag": "Environment",
    "application_name_tag": "Application Name",
    "owner_name_tag": "Owner Name",
    "owner_email_tag": "Owner Email",
    "cost_center_tag": "Cost Center",
    "cert_listener_name": "Certificate (Listener) Name",
    "cert_source": "Cert Source",
    "associated_listeners": "Bound HTTPS Listeners",
    "common_name": "Common Name (CN)",
    "san_dns_names": "SAN DNS Names",
    "issuer": "Issuer",
    "subject_full": "Full Subject",
    "not_before": "Issue Date (Not Before)",
    "not_after": "Expiry Date (Not After)",
    "days_until_expiry": "Days Until Expiry",
    "expiry_status": "Expiry Status",
    "serial_number": "Serial Number",
    "thumbprint": "Thumbprint",
    "signature_algorithm": "Signature Algorithm",
    "key_size": "Key Size (bits)",
    "key_vault_name": "Key Vault Name",
    "key_vault_secret_id": "Key Vault Secret ID",
    "cert_version_id": "KV Cert Version",
    "cert_enabled": "KV Cert Enabled",
    "all_tags_raw": "All Tags (raw JSON)",
    "access_notes": "Notes / Errors",
}

STATUS_COLORS = {
    "EXPIRED": "FFC7CE",
    "CRITICAL (<=15 days)": "FFC7CE",
    "WARNING (<=30 days)": "FFEB9C",
    "WATCH (<=60 days)": "FFF2CC",
    "OK": "C6EFCE",
    "Unknown": "D9D9D9",
}


def export_to_excel(records: list[CertRecord], out_path: str):
    rows = [asdict(r) for r in records]
    df = pd.DataFrame(rows, columns=COLUMN_ORDER) if rows else pd.DataFrame(columns=COLUMN_ORDER)
    df = df.rename(columns=HEADER_LABELS)

    df.to_excel(out_path, index=False, sheet_name="AppGW Certificates")

    wb = load_workbook(out_path)
    ws = wb["AppGW Certificates"]

    header_font = Font(bold=True, color="FFFFFF", name="Arial", size=10)
    header_fill = PatternFill("solid", start_color="305496")
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

    for row in ws.iter_rows(min_row=2):
        for cell in row:
            cell.font = Font(name="Arial", size=10)

    status_col_idx = COLUMN_ORDER.index("expiry_status") + 1
    for row in ws.iter_rows(min_row=2, min_col=status_col_idx, max_col=status_col_idx):
        for cell in row:
            color = STATUS_COLORS.get(cell.value, None)
            if color:
                cell.fill = PatternFill("solid", start_color=color)

    widths = {
        "Subscription Name": 24, "Subscription ID": 24, "Resource Group": 22,
        "App Gateway Name": 26, "Region": 14, "SKU": 20, "Provisioning State": 16,
        "Environment": 14, "Application Name": 22, "Owner Name": 18, "Owner Email": 26,
        "Cost Center": 14, "Certificate (Listener) Name": 24, "Cert Source": 12,
        "Bound HTTPS Listeners": 26, "Common Name (CN)": 28, "SAN DNS Names": 40,
        "Issuer": 34, "Full Subject": 34, "Issue Date (Not Before)": 20,
        "Expiry Date (Not After)": 20, "Days Until Expiry": 14, "Expiry Status": 18,
        "Serial Number": 20, "Thumbprint": 36, "Signature Algorithm": 18,
        "Key Size (bits)": 12, "Key Vault Name": 20, "Key Vault Secret ID": 50,
        "KV Cert Version": 28, "KV Cert Enabled": 12, "All Tags (raw JSON)": 40,
        "Notes / Errors": 40,
    }
    for idx, col_name in enumerate(df.columns, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = widths.get(col_name, 16)

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions

    summary_ws = wb.create_sheet("Summary", 0)
    summary_ws["A1"] = "Application Gateway Certificate Audit — Summary"
    summary_ws["A1"].font = Font(bold=True, size=14, name="Arial")
    summary_ws["A3"] = "Generated (UTC):"
    summary_ws["B3"] = datetime.datetime.utcnow().strftime("%Y-%m-%d %H:%M:%S")
    summary_ws["A4"] = "Total certificates found:"
    summary_ws["B4"] = len(records)
    summary_ws["A5"] = "Total App Gateways scanned:"
    summary_ws["B5"] = len({r.application_gateway_name + r.subscription_id for r in records})
    summary_ws["A6"] = "Total subscriptions with App Gateways:"
    summary_ws["B6"] = len({r.subscription_id for r in records})

    status_counts: dict[str, int] = {}
    for r in records:
        status_counts[r.expiry_status] = status_counts.get(r.expiry_status, 0) + 1

    summary_ws["A8"] = "Expiry Status Breakdown"
    summary_ws["A8"].font = Font(bold=True, name="Arial")
    row_cursor = 9
    for status, count in sorted(status_counts.items(), key=lambda x: -x[1]):
        summary_ws.cell(row=row_cursor, column=1, value=status)
        summary_ws.cell(row=row_cursor, column=2, value=count)
        color = STATUS_COLORS.get(status)
        if color:
            summary_ws.cell(row=row_cursor, column=1).fill = PatternFill("solid", start_color=color)
        row_cursor += 1

    for col, width in [("A", 32), ("B", 24)]:
        summary_ws.column_dimensions[col].width = width

    wb.save(out_path)
    print(f"\nExcel report saved: {out_path}")


if __name__ == "__main__":
    try:
        records = run_audit()
    except Exception as e:
        print("FATAL ERROR during audit:")
        traceback.print_exc()
        sys.exit(1)

    if not records:
        print("No Application Gateway certificates were found across any accessible subscription.")
        sys.exit(0)

    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")
    output_file = f"appgw_certificate_audit_{timestamp}.xlsx"
    export_to_excel(records, output_file)

    expired = sum(1 for r in records if r.expiry_status == "EXPIRED")
    critical = sum(1 for r in records if "CRITICAL" in (r.expiry_status or ""))
    print(f"\nSummary: {len(records)} certs total | {expired} EXPIRED | {critical} CRITICAL (<=15 days)")
