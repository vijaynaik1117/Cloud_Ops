#!/usr/bin/env python3
"""
Test Azure Monitor metrics access across all subscriptions
"""
from azure.identity import AzureCliCredential
from azure.mgmt.monitor import MonitorManagementClient
from azure.mgmt.subscription import SubscriptionClient
from azure.mgmt.storage import StorageManagementClient
from datetime import datetime, timedelta, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed
import sys

def test_storage_account(cred, sub_id, sub_name, acct):
    """Test a single storage account for metric access"""
    resource_id = acct.id
    account_name = acct.name
    rg = acct.id.split("/")[4]
    
    try:
        mc = MonitorManagementClient(cred, sub_id)
        end = datetime.now(timezone.utc)
        start = end - timedelta(days=7)  # 7 days should have data if account is active
        
        result = mc.metrics.list(
            resource_uri=resource_id,
            timespan=f"{start.isoformat()}/{end.isoformat()}",
            interval="PT1H",
            metricnames="Transactions",
            aggregation="Count",
        )
        
        # Count total datapoints
        total_points = 0
        max_count = 0
        for metric in result.value:
            for ts in metric.timeseries:
                for dp in ts.data:
                    val = getattr(dp, 'count', 0) or 0
                    if val > 0:
                        total_points += 1
                        if val > max_count:
                            max_count = val
        
        if total_points > 0:
            return {
                "subscription": sub_name,
                "sub_id": sub_id,
                "account": account_name,
                "resource_group": rg,
                "datapoints": total_points,
                "max_transactions": max_count,
                "peak_iops": round(max_count / 3600, 2) if max_count > 0 else 0,
                "status": "SUCCESS"
            }
        else:
            return {
                "subscription": sub_name,
                "sub_id": sub_id,
                "account": account_name,
                "resource_group": rg,
                "datapoints": 0,
                "status": "NO_DATA"
            }
            
    except Exception as e:
        error_msg = str(e)
        if "AuthorizationFailed" in error_msg:
            status = "PERMISSION_DENIED"
        elif "InvalidSubscriptionId" in error_msg:
            status = "INVALID_SUB"
        else:
            status = f"ERROR: {error_msg[:50]}"
            
        return {
            "subscription": sub_name,
            "sub_id": sub_id,
            "account": account_name,
            "resource_group": rg,
            "status": status,
            "error": error_msg[:100]
        }

def main():
    print("=" * 80)
    print("  AZURE METRICS ACCESS TEST - ALL SUBSCRIPTIONS")
    print("=" * 80)
    
    # Authenticate
    print("\n🔐 Authenticating...")
    try:
        cred = AzureCliCredential()
        sub_client = SubscriptionClient(cred)
        print("   ✅ Authenticated successfully")
    except Exception as e:
        print(f"   ❌ Authentication failed: {e}")
        print("   Make sure you're logged in with: az login")
        sys.exit(1)
    
    # Get all subscriptions
    print("\n📋 Discovering subscriptions...")
    subscriptions = []
    try:
        for sub in sub_client.subscriptions.list():
            if sub.state.lower() == "enabled":
                subscriptions.append(sub)
        print(f"   Found {len(subscriptions)} enabled subscription(s)")
    except Exception as e:
        print(f"   ❌ Failed to list subscriptions: {e}")
        sys.exit(1)
    
    if not subscriptions:
        print("   ❌ No subscriptions found")
        sys.exit(1)
    
    # Collect all storage accounts
    print("\n📦 Collecting storage accounts...")
    all_accounts = []
    skipped_subs = []
    
    for sub in subscriptions:
        sub_id = sub.subscription_id
        sub_name = sub.display_name or sub_id
        
        try:
            storage_client = StorageManagementClient(cred, sub_id)
            accounts = list(storage_client.storage_accounts.list())
            print(f"   {sub_name[:50]:<50} : {len(accounts):>4} accounts")
            
            for acct in accounts:
                all_accounts.append({
                    "sub_id": sub_id,
                    "sub_name": sub_name,
                    "acct": acct
                })
                
        except Exception as e:
            error = str(e)
            if "AuthorizationFailed" in error:
                status = "⚠️  PERMISSION DENIED"
            elif "InvalidSubscriptionId" in error:
                status = "⚠️  INVALID SUB"
            else:
                status = f"⚠️  ERROR"
            print(f"   {sub_name[:50]:<50} : {status}")
            skipped_subs.append({"sub_name": sub_name, "error": error[:100]})
    
    total_accounts = len(all_accounts)
    print(f"\n   Total accounts to test: {total_accounts}")
    
    if total_accounts == 0:
        print("\n❌ No storage accounts found to test. Check permissions.")
        sys.exit(1)
    
    # Test accounts in parallel
    print(f"\n🔍 Testing {total_accounts} storage accounts (max 10 parallel)...")
    print("-" * 80)
    
    results = []
    with ThreadPoolExecutor(max_workers=10) as executor:
        futures = []
        for item in all_accounts:
            future = executor.submit(
                test_storage_account,
                cred,
                item["sub_id"],
                item["sub_name"],
                item["acct"]
            )
            futures.append(future)
        
        # Collect results with progress
        completed = 0
        for future in as_completed(futures):
            result = future.result()
            results.append(result)
            completed += 1
            
            # Print progress
            status_icon = "✅" if result["status"] == "SUCCESS" else "❌" if "ERROR" in result["status"] or result["status"] == "NO_DATA" else "⚠️"
            account_name = result.get("account", "Unknown")[:40]
            
            if result["status"] == "SUCCESS":
                print(f"   {status_icon} {account_name:<40} : {result['datapoints']:>4} datapoints, Peak IOPS: {result.get('peak_iops', 0):>6.2f}")
            elif result["status"] == "NO_DATA":
                print(f"   {status_icon} {account_name:<40} : No metric data (account may be idle)")
            elif result["status"] == "PERMISSION_DENIED":
                print(f"   {status_icon} {account_name:<40} : Permission denied")
            else:
                print(f"   {status_icon} {account_name:<40} : {result['status'][:30]}")
    
    # Summary
    print("\n" + "=" * 80)
    print("  SUMMARY")
    print("=" * 80)
    
    success = [r for r in results if r["status"] == "SUCCESS"]
    no_data = [r for r in results if r["status"] == "NO_DATA"]
    permission_denied = [r for r in results if r["status"] == "PERMISSION_DENIED"]
    errors = [r for r in results if "ERROR" in r["status"] or r["status"] not in ["SUCCESS", "NO_DATA", "PERMISSION_DENIED"]]
    
    print(f"\n   ✅ Successful (with data) : {len(success):>4}")
    print(f"   ⚠️  No data found          : {len(no_data):>4}")
    print(f"   🔒 Permission denied      : {len(permission_denied):>4}")
    print(f"   ❌ Errors                 : {len(errors):>4}")
    print(f"   📊 Total tested           : {len(results):>4}")
    
    if len(success) > 0:
        print("\n   ✅ Found working accounts! The script should work on these:")
        print("   " + "-" * 76)
        for r in success[:5]:  # Show first 5
            print(f"   • {r['account']:<30} ({r['subscription'][:30]})")
        if len(success) > 5:
            print(f"   ... and {len(success) - 5} more")
    
    if permission_denied:
        print("\n   🔒 Some subscriptions returned 'Permission Denied'.")
        print("   You need at least 'Reader' or 'Monitoring Reader' role on:")
        for r in permission_denied[:3]:
            print(f"   • {r['subscription']} (check role assignments)")
    
    if errors:
        print("\n   ❌ Some subscriptions had other errors. Check the details above.")
    
    if skipped_subs:
        print(f"\n   ⚠️  Skipped {len(skipped_subs)} subscription(s) due to access issues:")
        for s in skipped_subs[:3]:
            print(f"   • {s['sub_name']}: {s['error'][:60]}...")
    
    print("\n" + "=" * 80)
    print("  RECOMMENDATIONS")
    print("=" * 80)
    
    if len(success) > 0:
        print("\n   ✅ The script CAN work! Run it with:")
        print(f"      python azure_storage_report_v5.py --auth cli --days 30")
        print("\n   If you want to test just the working subscriptions, edit the script")
        print("   or use a subscription filter.")
    else:
        print("\n   ⚠️  No working accounts found. Common issues:")
        print("   1. Your identity needs 'Reader' or 'Monitoring Reader' role")
        print("   2. Storage accounts are new and have no transaction data yet")
        print("   3. You might need to add --auth cli to force Azure CLI auth")
    
    print("\n✨ Test complete!")
    print("   If you have working accounts, the original script should work.")
    print("   Run: python azure_storage_report_v5.py --auth cli --days 30 --workers 5")

if __name__ == "__main__":
    main()    