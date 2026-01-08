# Login to Azure
Connect-AzAccount

# Path to Excel file
$excelPath = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Storage_Invetory\storage_accounts.xlsx"

# Import Excel
$storageList = Import-Excel $excelPath

# Output array
$output = @()

foreach ($item in $storageList) {

    Write-Host "Processing $($item.StorageAccountName) in $($item.SubscriptionId)"

    # Set subscription context
    Set-AzContext -SubscriptionId $item.SubscriptionId | Out-Null

    # Get storage account
    $sa = Get-AzStorageAccount | Where-Object {
        $_.StorageAccountName -eq $item.StorageAccountName
    }

    if ($sa) {
        $owner = $sa.Tags["Owner"]

        $output += [PSCustomObject]@{
            StorageAccountName = $sa.StorageAccountName
            SubscriptionId     = $item.SubscriptionId
            ResourceGroup      = $sa.ResourceGroupName
            OwnerTag           = if ($owner) { $owner } else { "NOT SET" }
        }
    }
    else {
        $output += [PSCustomObject]@{
            StorageAccountName = $item.StorageAccountName
            SubscriptionId     = $item.SubscriptionId
            ResourceGroup      = "NOT FOUND"
            OwnerTag           = "NOT FOUND"
        }
    }
}

# Export result
$output | Export-Excel "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Storage_Invetory\storage_owner_report.xlsx" -AutoSize
