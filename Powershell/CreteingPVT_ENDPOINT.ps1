# ============================================================
# Create Blob and DFS Private Endpoints for ADLS Gen2 Accounts
# DNS Zone Integration: Disabled
# ============================================================

Connect-AzAccount

$Configurations = @(
    @{
        Subscription     = "alz-fr-pg-p-dmap"
        ResourceGroup    = "rg-euw-fr-pg-p-dmap"
        StorageAccount   = "dlsadcfrpgstddockp"
        VNetName         = "vnet-euw-fr-pg-p-dmap"
        SubnetName       = "snet-euw-fr-pg-p-dmapprivep"
    },
    @{
        Subscription     = "alz-nl-hq-p-dmapstore"
        ResourceGroup    = "rg-euw-nl-hq-p-dmapstore"
        StorageAccount   = "dlsadcnlhqstddockp"
        VNetName         = "vnet-euw-nl-hq-p-dmapstore"
        SubnetName       = "snet-euw-nl-hq-p-dmapprivepstore"
    },
    @{
        Subscription     = "alz-gb-cg-d-dmap"
        ResourceGroup    = "rg-euw-gb-cg-d-dmap"
        StorageAccount   = "dlsadcgbcgstddockd"
        VNetName         = "vnet-euw-gb-cg-d-dmap"
        SubnetName       = "snet-euw-gb-cg-d-dmapprivep"
    },
    @{
        Subscription     = "alz-gb-cg-p-dmap"
        ResourceGroup    = "rg-euw-gb-cg-p-dmap"
        StorageAccount   = "dlsadcgbcgstddockp"
        VNetName         = "vnet-euw-gb-cg-p-dmap"
        SubnetName       = "snet-euw-gb-cg-p-dmapprivep"
    }
)

foreach ($Config in $Configurations) {

    Write-Host "Processing $($Config.StorageAccount)..." -ForegroundColor Cyan

    Set-AzContext -SubscriptionName $Config.Subscription

    $Storage = Get-AzStorageAccount `
        -ResourceGroupName $Config.ResourceGroup `
        -Name $Config.StorageAccount

    $Vnet = Get-AzVirtualNetwork `
        -ResourceGroupName $Config.ResourceGroup `
        -Name $Config.VNetName

    $Subnet = Get-AzVirtualNetworkSubnetConfig `
        -Name $Config.SubnetName `
        -VirtualNetwork $Vnet

    # --------------------------------------------------------
    # Blob Private Endpoint
    # --------------------------------------------------------

    $BlobPEName = "pe-$($Config.StorageAccount)-blob"

    $BlobConnection = New-AzPrivateLinkServiceConnection `
        -Name "$BlobPEName-conn" `
        -PrivateLinkServiceId $Storage.Id `
        -GroupId "blob"

    New-AzPrivateEndpoint `
        -Name $BlobPEName `
        -ResourceGroupName $Config.ResourceGroup `
        -Location $Storage.Location `
        -Subnet $Subnet `
        -PrivateLinkServiceConnection $BlobConnection

    Write-Host "Created: $BlobPEName" -ForegroundColor Green

    # --------------------------------------------------------
    # DFS Private Endpoint
    # --------------------------------------------------------

    $DfsPEName = "pe-$($Config.StorageAccount)-dfs"

    $DfsConnection = New-AzPrivateLinkServiceConnection `
        -Name "$DfsPEName-conn" `
        -PrivateLinkServiceId $Storage.Id `
        -GroupId "dfs"

    New-AzPrivateEndpoint `
        -Name $DfsPEName `
        -ResourceGroupName $Config.ResourceGroup `
        -Location $Storage.Location `
        -Subnet $Subnet `
        -PrivateLinkServiceConnection $DfsConnection

    Write-Host "Created: $DfsPEName" -ForegroundColor Green
}

Write-Host "All Private Endpoints created successfully." -ForegroundColor Yellow