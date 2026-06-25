from azure.identity import DefaultAzureCredential
from azure.mgmt.network import NetworkManagementClient
from azure.mgmt.resource import SubscriptionClient
import pandas as pd
from datetime import datetime

credential = DefaultAzureCredential()

rows = []

subs = SubscriptionClient(credential)

for sub in subs.subscriptions.list():

    subscription_id = sub.subscription_id
    subscription_name = sub.display_name

    print(f"Checking {subscription_name}")

    network_client = NetworkManagementClient(
        credential,
        subscription_id
    )

    app_gateways = network_client.application_gateways.list_all()

    for agw in app_gateways:

        tags = agw.tags or {}

        app_name = tags.get("Application","N/A")
        owner_name = tags.get("Owner","N/A")
        owner_email = tags.get("OwnerEmail","N/A")
        environment = tags.get("Environment","N/A")

        ssl_certs = agw.ssl_certificates or []

        for cert in ssl_certs:

            expiry_date = "Unknown"

            if hasattr(cert, "public_cert_data") and cert.public_cert_data:
                expiry_date = "Uploaded Certificate"

            kv_secret_id = getattr(cert, "key_vault_secret_id", None)

            listener_names = []

            for listener in agw.http_listeners:

                if listener.ssl_certificate:
                    cert_id = listener.ssl_certificate.id

                    if cert_id and cert.name in cert_id:
                        listener_names.append(listener.name)

            rows.append({
                "Subscription": subscription_name,
                "ResourceGroup": agw.id.split("/")[4],
                "ApplicationGateway": agw.name,
                "Location": agw.location,
                "SKU": agw.sku.name,
                "ApplicationName": app_name,
                "OwnerName": owner_name,
                "OwnerEmail": owner_email,
                "Environment": environment,
                "CertificateName": cert.name,
                "ListenerNames": ",".join(listener_names),
                "KeyVaultSecretId": kv_secret_id,
                "ExpiryDate": expiry_date
            })

df = pd.DataFrame(rows)

df.to_csv(
    "appgateway_certificates.csv",
    index=False
)

print("Report Generated")