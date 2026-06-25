$ctx = New-AzStorageContext `
    -StorageAccountName $storageAccount `
    -UseConnectedAccount

# List all shares
Get-AzStorageShare -Context $ctx | 
    Select-Object Name, 
                  @{N="QuotaGB";E={$_.Properties.Quota}},
                  @{N="LastModified";E={$_.Properties.LastModified}} |
    Format-Table -AutoSize