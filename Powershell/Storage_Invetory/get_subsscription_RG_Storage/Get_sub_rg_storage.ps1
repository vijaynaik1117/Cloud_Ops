# Script to get all subscriptions, resource groups, and storage accounts
Write-Host "Starting Azure Storage Account Inventory..." -ForegroundColor Green
Write-Host "=" * 60 -ForegroundColor Green

# Login to Azure if not already logged in
try {
    $context = Get-AzContext
    if (!$context) {
        Write-Host "Please login to Azure..." -ForegroundColor Yellow
        Connect-AzAccount
    }
} catch {
    Connect-AzAccount
}

# Get all subscriptions
$subscriptions = Get-AzSubscription

# Initialize array to store results
$results = @()

# Loop through each subscription
foreach ($sub in $subscriptions) {
    Write-Host "`nProcessing Subscription: $($sub.Name)" -ForegroundColor Cyan
    
    # Set the current subscription context
    Set-AzContext -SubscriptionId $sub.Id | Out-Null
    
    # Get all resource groups in the current subscription
    $resourceGroups = Get-AzResourceGroup
    
    foreach ($rg in $resourceGroups) {
        # Get all storage accounts in the current resource group
        $storageAccounts = Get-AzStorageAccount -ResourceGroupName $rg.ResourceGroupName -ErrorAction SilentlyContinue
        
        foreach ($sa in $storageAccounts) {
            # Create custom object with the information
            $result = [PSCustomObject]@{
                SubscriptionName = $sub.Name
                SubscriptionId   = $sub.Id
                ResourceGroup    = $rg.ResourceGroupName
                StorageAccount   = $sa.StorageAccountName
                Location         = $sa.Location
                Sku              = $sa.Sku.Name
                Kind             = $sa.Kind
            }
            $results += $result
        }
    }
}

# Display results in table format
Write-Host "`n" + "=" * 60 -ForegroundColor Green
Write-Host "STORAGE ACCOUNT INVENTORY RESULTS" -ForegroundColor Green
Write-Host "=" * 60 -ForegroundColor Green
$results | Format-Table -AutoSize

# Export to CSV
$csvPath = "StorageAccountInventory_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$results | Export-Csv -Path $csvPath -NoTypeInformation
Write-Host "`nResults exported to: $csvPath" -ForegroundColor Yellow

# Summary
Write-Host "`nSUMMARY" -ForegroundColor Green
Write-Host "-" * 30
Write-Host "Total Subscriptions: $($subscriptions.Count)"
Write-Host "Total Storage Accounts: $($results.Count)"