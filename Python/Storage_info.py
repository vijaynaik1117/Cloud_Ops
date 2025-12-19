import csv
import json
import requests

# ------------------------------
# CONFIGURATION
# ------------------------------
INPUT_FILE = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_list.csv"
OUTPUT_JSON = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_inventory.json"
OUTPUT_CSV = r"C:\Users\NaikVija\Scripts\Cloud_Ops\Python\storage_inventory.csv"

# Paste your token
BEARER_TOKEN = "eyJ0eXAiOiJKV1QiLCJhbGciOiJSUzI1NiIsIng1dCI6InJ0c0ZULWItN0x1WTdEVlllU05LY0lKN1ZuYyIsImtpZCI6InJ0c0ZULWItN0x1WTdEVlllU05LY0lKN1ZuYyJ9.eyJhdWQiOiJodHRwczovL21hbmFnZW1lbnQuYXp1cmUuY29tLyIsImlzcyI6Imh0dHBzOi8vc3RzLndpbmRvd3MubmV0LzdiODFjY2M1LWJhMzUtNGJmOC04NTRmLTQ5ZjljMDJkM2ZiMS8iLCJpYXQiOjE3NjUzMDE1ODYsIm5iZiI6MTc2NTMwMTU4NiwiZXhwIjoxNzY1MzA3MjQ0LCJhY3IiOiIxIiwiYWNycyI6WyJwMSJdLCJhaW8iOiJBWlFBYS84YUFBQUFlYW84bE0wa0FlcHlvc29pbVV0QkFKS3BpRDJxcC9iMnk1aSsrcmk0Um1KREh4VFFpY1FwMGdhdHBQeU10RU1ucWQ3WHVmS0czaTZNR09vS3p4dVlORnVlb0trK1dpN2wra0RIc0xEMTNrL1VCMTM2aGlOaU1OaXU0MlFJUi9RZnlYeVlzWUNyUlhXTlJFU0djYlhSbXVNamdRR2w0Ry93Vlh2QmJvK0t6TGo2QjlEQzVsZGJEK1AvQzN2eHZKc0siLCJhbXIiOlsicHdkIiwibWZhIl0sImFwcGlkIjoiMDRiMDc3OTUtOGRkYi00NjFhLWJiZWUtMDJmOWUxYmY3YjQ2IiwiYXBwaWRhY3IiOiIwIiwiZmFtaWx5X25hbWUiOiJOYWlrIiwiZ2l2ZW5fbmFtZSI6IlZpamF5IiwiZ3JvdXBzIjpbIjgyYTQwYTFmLTk1MTItNDY1ZC04NTkwLWEwMzExMDA3YjMxYSIsIjExOTc5YjMyLTVhZDEtNGIwNS04MTkyLWJhNzZmMjMxYTRhNiIsIjEyYmNkODM1LTI0YzMtNDZlMy05ZDI2LWM2MmI3ZDgzOGNhOSIsIjlmZjc5MTYxLWIwZTktNDZjNC05YjgxLWM0ZjYzNTQzN2FmMyIsIjk5OGRkODc1LTExNmEtNDgwMS05NjI1LTE3MjJjNzYyNWRiNCIsIjNmMjJmZTgyLWVjMTktNDBmMy1hNmIyLTczMGRmOTc1YWM2OCIsIjkyODJhMmExLTQ1NjAtNDRkMy1iYTk0LTRlNTNmMzcwZjRkNCIsIjUzNjg4ZGFkLWVlOTktNDc2Ny1iMjJjLWMzN2UyN2I5MDc0MSIsImYyMjE5MWIxLTk2MzctNGFmOC1hYmYxLTRlNmM2YzlhNDQ3MCIsIjkyMjRiNWNjLTg4YWUtNDg4YS1hZGVkLWRlMjZlMzZiNWIwZiJdLCJpZHR5cCI6InVzZXIiLCJpcGFkZHIiOiIxMDMuMTkyLjMzLjIyIiwibmFtZSI6IlZpamF5IE5haWsgKEFkbWluKSIsIm9pZCI6IjBlYmViYzc1LTg5ZjYtNGY2ZS1iNmFjLTk3ZmYwYTg5MjU4OCIsIm9ucHJlbV9zaWQiOiJTLTEtNS0yMS0yNzY1MzY5OTU1LTI4NTU5NjE2NTgtNjgxNzYyMjM4LTEwNzU1MyIsInB1aWQiOiIxMDAzMjAwNEQ4QzYyQkEwIiwicmgiOiIxLkFYTUF4Y3lCZXpXNi1FdUZUMG41d0MwX3NVWklmM2tBdXRkUHVrUGF3ZmoyTUJOekFDUnpBQS4iLCJzY3AiOiJ1c2VyX2ltcGVyc29uYXRpb24iLCJzaWQiOiIwMGE4Y2IwOS01NzY5LTA2YjQtMzU5OS1lNzEyZTg3M2FlY2MiLCJzdWIiOiI2RE5fWTZjYVBDcTM4RE9McHRvZHUzLTUwTkxVazNLTkxoWkY0VDhIaHp3IiwidGlkIjoiN2I4MWNjYzUtYmEzNS00YmY4LTg1NGYtNDlmOWMwMmQzZmIxIiwidW5pcXVlX25hbWUiOiJhZG0tdmlqYXkubmFpa0BzaHZlbmVyZ3kuY29tIiwidXBuIjoiYWRtLXZpamF5Lm5haWtAc2h2ZW5lcmd5LmNvbSIsInV0aSI6InBqUjJvSmYtSEVhbUdEUW9ScnNCQUEiLCJ2ZXIiOiIxLjAiLCJ3aWRzIjpbImI3OWZiZjRkLTNlZjktNDY4OS04MTQzLTc2YjE5NGU4NTUwOSJdLCJ4bXNfYWN0X2ZjdCI6IjUgMyIsInhtc19mdGQiOiJQTWZKMWhxenNEZDAwRk1GTF9UTlMyQjFkU1pielA3Xy1kTGZ5V3dVYWpZQlpYVnliM0JsYm05eWRHZ3RaSE50Y3ciLCJ4bXNfaWRyZWwiOiIxIDgiLCJ4bXNfc3ViX2ZjdCI6IjMgMTYiLCJ4bXNfdGNkdCI6MTQ2ODU2OTY1M30.i2CTxLrJp3jgF5fQHof1BGyr3GdCdHhyOkj08_9lf-cqTw4m0m6K0_xkEmPwDqebQGWNLQOEqYFzBEn2cQCdyHW2X_BdZ50dKqWI7x4RX2jRY3A7C32gC_kX_wbpGwg0B9GGCejLO8sIh4Pb35NTYq6tbOoq4cz5Yl9v0I4RVd8PiZF8sqxW3LKFrn3hsRgRmSsQsZUAQK1Op9cv89jz4FtO_IsXD_esapK4sORYK3MGVIhmNtT4NZvml0nIBKigOT7E57G2c7YoHq3UtTGKnBm2ZD0CMfQNSFANsBjnF-NUK4KSj_TMB8Vkx7udWxJpfOZjeZ6iRDZhlDOhT57hQQ"

headers = {
    "Authorization": f"Bearer {BEARER_TOKEN}",
    "Content-Type": "application/json"
}

# ------------------------------
# API CALL WRAPPER
# ------------------------------
def call_rest(url):
    response = requests.get(url, headers=headers)
    if response.status_code != 200:
        print(f"[ERROR {response.status_code}] {url}")
        return None
    return response.json()

# ------------------------------
# STORAGE DATA FUNCTIONS
# ------------------------------
def get_container_count(sub, rg, sa):
    url = f"https://management.azure.com/subscriptions/{sub}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}/blobServices/default/containers?api-version=2023-05-01"
    data = call_rest(url)
    return len(data.get("value", [])) if data else 0

def get_fileshare_count(sub, rg, sa):
    url = f"https://management.azure.com/subscriptions/{sub}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}/fileServices/default/shares?api-version=2023-05-01"
    data = call_rest(url)
    return len(data.get("value", [])) if data else 0

def get_queue_count(sub, rg, sa):
    url = f"https://management.azure.com/subscriptions/{sub}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}/queueServices/default/queues?api-version=2023-05-01"
    data = call_rest(url)
    return len(data.get("value", [])) if data else 0

def get_table_count(sub, rg, sa):
    url = f"https://management.azure.com/subscriptions/{sub}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}/tableServices/default/tables?api-version=2023-05-01"
    data = call_rest(url)
    return len(data.get("value", [])) if data else 0

# ------------------------------
# STORAGE METRICS
# ------------------------------
def get_storage_metrics(sub, rg, sa):
    url = f"https://management.azure.com/subscriptions/{sub}/resourceGroups/{rg}/providers/Microsoft.Storage/storageAccounts/{sa}/providers/Microsoft.Insights/metrics?api-version=2018-01-01&metricnames=UsedCapacity,Transactions,Ingress,Egress,Availability,SuccessE2ELatency,SuccessServerLatency"
    data = call_rest(url)

    metrics = {
        "UsedCapacityGB": "",
        "Transactions": "",
        "SuccessE2ELatencyMs": "",
        "SuccessServerLatencyMs": "",
        "AvailabilityPercent": ""
    }

    if not data or "value" not in data:
        return metrics

    # Parse metrics
    for metric in data["value"]:
        name = metric["name"]["value"]
        timeseries = metric["timeseries"]
        if not timeseries or "data" not in timeseries[0]:
            continue
        
        datapoints = timeseries[0]["data"]

        if not datapoints:
            continue

        latest = datapoints[-1]

        if name == "UsedCapacity":
            metrics["UsedCapacityGB"] = round(latest.get("total", 0) / 1024 / 1024 / 1024, 2)
        if name == "Transactions":
            metrics["Transactions"] = latest.get("total", 0)
        if name == "SuccessE2ELatency":
            metrics["SuccessE2ELatencyMs"] = latest.get("average", 0)
        if name == "SuccessServerLatency":
            metrics["SuccessServerLatencyMs"] = latest.get("average", 0)
        if name == "Availability":
            metrics["AvailabilityPercent"] = latest.get("average", 0)

    return metrics

# ------------------------------
# MAIN
# ------------------------------
def main():
    final_output = []

    with open(INPUT_FILE, mode="r") as file:
        reader = csv.DictReader(file)

        for row in reader:
            sub = row["subscriptionId"]
            rg = row["resourceGroup"]
            sa = row["storageAccount"]

            print(f"\nProcessing: {sa}")

            metrics = get_storage_metrics(sub, rg, sa)

            result = {
                "subscriptionId": sub,
                "resourceGroup": rg,
                "storageAccount": sa,
                "containerCount": get_container_count(sub, rg, sa),
                "fileShareCount": get_fileshare_count(sub, rg, sa),
                "queueCount": get_queue_count(sub, rg, sa),
                "tableCount": get_table_count(sub, rg, sa),
                **metrics  # merge metrics into output
            }

            final_output.append(result)

    # ------------------------------
    # WRITE JSON OUTPUT
    # ------------------------------
    with open(OUTPUT_JSON, "w") as out_json:
        json.dump(final_output, out_json, indent=4)
    
    # ------------------------------
    # WRITE CSV OUTPUT
    # ------------------------------
    keys = final_output[0].keys()
    with open(OUTPUT_CSV, "w", newline="") as out_csv:
        writer = csv.DictWriter(out_csv, keys)
        writer.writeheader()
        writer.writerows(final_output)

    print(f"\n✔ JSON saved → {OUTPUT_JSON}")
    print(f"✔ CSV saved → {OUTPUT_CSV}")


if __name__ == "__main__":
    main()
