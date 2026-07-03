#!/usr/bin/env python3
"""
create-multi-subscription-sp.py
Equivalent to the Bash script for creating Service Principal across multiple subscriptions
"""

import os
import json
import subprocess
import sys
from typing import List, Dict, Optional

# Colors for terminal output
class Colors:
    GREEN = '\033[0;32m'
    YELLOW = '\033[1;33m'
    RED = '\033[0;31m'
    BLUE = '\033[0;34m'
    NC = '\033[0m'  # No Color

def print_info(msg: str) -> None:
    print(f"{Colors.GREEN}[INFO]{Colors.NC} {msg}")

def print_warn(msg: str) -> None:
    print(f"{Colors.YELLOW}[WARN]{Colors.NC} {msg}")

def print_error(msg: str) -> None:
    print(f"{Colors.RED}[ERROR]{Colors.NC} {msg}")

def print_header(msg: str) -> None:
    print(f"\n{Colors.BLUE}{'='*64}{Colors.NC}")
    print(f"{Colors.BLUE}  {msg}{Colors.NC}")
    print(f"{Colors.BLUE}{'='*64}{Colors.NC}")

def run_az_command(cmd: List[str], capture_output: bool = True) -> Optional[dict]:
    """
    Run Azure CLI command and return JSON output
    """
    try:
        result = subprocess.run(
            cmd,
            capture_output=capture_output,
            text=True,
            check=False
        )
        
        if result.returncode != 0:
            print_error(f"Command failed: {' '.join(cmd)}")
            print_error(f"Error: {result.stderr}")
            return None
        
        if capture_output and result.stdout:
            return json.loads(result.stdout)
        return {"success": True}
    
    except json.JSONDecodeError as e:
        print_error(f"Failed to parse JSON: {e}")
        print_error(f"Output: {result.stdout}")
        return None
    except Exception as e:
        print_error(f"Unexpected error: {e}")
        return None

def get_subscriptions() -> List[Dict[str, str]]:
    """
    Get all Azure subscriptions
    """
    print_info("Fetching subscriptions...")
    
    result = run_az_command(["az", "account", "list", "--query", "[].{name:name, id:id, tenantId:tenantId}"])
    
    if not result:
        return []
    
    return result

def create_service_principal(name: str, scopes: str, role: str = "Monitoring Reader") -> Optional[Dict]:
    """
    Create a Service Principal with the specified scopes
    """
    print_info(f"Creating Service Principal: {name}")
    
    cmd = [
        "az", "ad", "sp", "create-for-rbac",
        "--name", name,
        "--role", role,
        "--scopes", scopes,
        "--output", "json"
    ]
    
    result = run_az_command(cmd)
    
    if result:
        print_info(f"✅ Service Principal '{name}' created successfully!")
        return result
    
    return None

def create_multi_subscription_sp():
    """
    Main function to create Service Principal for multiple subscriptions
    """
    print_header("🔐 Creating Service Principal for Multiple Subscriptions")
    
    # Step 1: Check if user is logged in
    print_info("Checking Azure login status...")
    login_check = run_az_command(["az", "account", "show", "--query", "id"])
    
    if not login_check:
        print_warn("Not logged in. Please login first...")
        login_result = run_az_command(["az", "login", "--use-device-code"])
        if not login_result:
            print_error("Login failed. Please run 'az login --use-device-code' manually.")
            sys.exit(1)
    
    # Step 2: Get all subscriptions
    subscriptions = get_subscriptions()
    
    if not subscriptions:
        print_error("No subscriptions found or failed to fetch subscriptions.")
        sys.exit(1)
    
    print_info(f"Found {len(subscriptions)} subscriptions:")
    for sub in subscriptions:
        print(f"  📋 {sub['name']} ({sub['id']})")
    
    # Step 3: Build scope string for all subscriptions
    scopes = " ".join([f"/subscriptions/{sub['id']}" for sub in subscriptions])
    
    print_info(f"Created scopes for all subscriptions")
    print_info(f"  Scopes: {scopes[:100]}...")  # Truncate for display
    
    # Step 4: Create Service Principal
    sp_name = "observability-exporter-multi"
    sp_data = create_service_principal(sp_name, scopes, "Monitoring Reader")
    
    if not sp_data:
        print_error("Failed to create Service Principal.")
        sys.exit(1)
    
    # Step 5: Display results
    print_header("✅ Service Principal Created Successfully!")
    
    print("\n📋 Credentials:")
    print(f"  {Colors.GREEN}appId:{Colors.NC}      {sp_data.get('appId', 'N/A')}")
    print(f"  {Colors.GREEN}tenant:{Colors.NC}       {sp_data.get('tenant', 'N/A')}")
    print(f"  {Colors.YELLOW}password:{Colors.NC}     {sp_data.get('password', 'N/A')}")
    print(f"  {Colors.BLUE}displayName:{Colors.NC}  {sp_data.get('displayName', 'N/A')}")
    
    # Step 6: Save credentials to file
    save_credentials(sp_data, subscriptions)
    
    # Step 7: Test the Service Principal
    test_service_principal(sp_data)
    
    print_header("🎉 Setup Complete!")
    print("\n📋 Next Steps:")
    print("  1. Export credentials as environment variables:")
    print("     export AZURE_TENANT_ID=<tenant>")
    print("     export AZURE_CLIENT_ID=<appId>")
    print("     export AZURE_CLIENT_SECRET=<password>")
    print("     export AZURE_SUBSCRIPTION_ID=<subscription-id>")
    print("\n  2. Deploy Azure Metrics Exporter with these credentials")
    print("  3. Configure Prometheus to scrape metrics")
    
    return sp_data

def save_credentials(sp_data: Dict, subscriptions: List[Dict]):
    """
    Save credentials to a file for later use
    """
    try:
        os.makedirs("~/observability-stack", exist_ok=True)
        
        creds_file = os.path.expanduser("~/observability-stack/azure-creds.env")
        
        with open(creds_file, 'w') as f:
            f.write(f"# Azure Credentials for Observability\n")
            f.write(f"# Created: {__import__('datetime').datetime.now()}\n\n")
            f.write(f"AZURE_TENANT_ID={sp_data.get('tenant', '')}\n")
            f.write(f"AZURE_CLIENT_ID={sp_data.get('appId', '')}\n")
            f.write(f"AZURE_CLIENT_SECRET={sp_data.get('password', '')}\n")
            f.write(f"AZURE_SUBSCRIPTION_ID={subscriptions[0]['id'] if subscriptions else ''}\n")
            f.write(f"\n# All subscriptions accessible by this SP:\n")
            for sub in subscriptions:
                f.write(f"#   {sub['name']} ({sub['id']})\n")
        
        print_info(f"✅ Credentials saved to: {creds_file}")
        
    except Exception as e:
        print_warn(f"Failed to save credentials: {e}")

def test_service_principal(sp_data: Dict):
    """
    Test the Service Principal by logging in
    """
    print_info("Testing Service Principal...")
    
    cmd = [
        "az", "login",
        "--service-principal",
        "--username", sp_data.get('appId', ''),
        "--password", sp_data.get('password', ''),
        "--tenant", sp_data.get('tenant', '')
    ]
    
    result = run_az_command(cmd, capture_output=False)
    
    if result is not None:
        print_info("✅ Service Principal authentication successful!")
        
        # Test API access
        print_info("Testing API access...")
        test_cmd = ["az", "storage", "account", "list", "--query", "[].name", "--output", "json"]
        test_result = run_az_command(test_cmd)
        
        if test_result is not None:
            storage_accounts = test_result
            print_info(f"✅ API access successful! Found {len(storage_accounts)} storage accounts.")
            if storage_accounts:
                for acc in storage_accounts[:5]:
                    print(f"  📦 {acc}")
        else:
            print_warn("⚠️ API access test failed - check permissions")
    else:
        print_error("❌ Service Principal authentication failed!")

class AzureServicePrincipalManager:
    """
    Alternative: Class-based approach using Azure SDK (requires additional packages)
    """
    def __init__(self):
        try:
            from azure.identity import AzureCliCredential
            from azure.mgmt.resource import SubscriptionClient
            self.credential = AzureCliCredential()
            self.subscription_client = SubscriptionClient(self.credential)
        except ImportError:
            print_warn("Azure SDK not installed. Use: pip install azure-identity azure-mgmt-resource")
            self.credential = None
    
    def get_subscriptions_sdk(self):
        """
        Get subscriptions using Azure SDK (alternative to CLI)
        """
        if not self.credential:
            return []
        
        try:
            subscriptions = list(self.subscription_client.subscriptions.list())
            return [{"name": s.display_name, "id": s.subscription_id} for s in subscriptions]
        except Exception as e:
            print_error(f"Failed to get subscriptions via SDK: {e}")
            return []

def main():
    """
    Main entry point
    """
    # Check for required dependencies
    try:
        import json
        import subprocess
    except ImportError as e:
        print_error(f"Missing required module: {e}")
        sys.exit(1)
    
    # Run the main function
    create_multi_subscription_sp()

if __name__ == "__main__":
    main()