# ===============================
# Storage Deep Inventory Collector
# ===============================

param(
    [string]$ExcelFile = "C:\StorageReports\Subscriptionlist.xlsx",
    [string]$OutputCSV = "C:\StorageReports\StorageInventoryFull.csv"
)

Import-Module ImportExcel

# Read subscription list
$Subscriptions = Import-Excel -Path $ExcelFile | Select-Object -ExpandProperty Subscription

$Result = @()

# Login
Connect-AzAccount | Out-Null

foreach ($Sub in $Subscriptions) {

    Write-Host "Processing Subscription: $Sub" -ForegroundColor Cyan
    Set-AzContext -SubscriptionId $Sub | Out-Null

    # Fetch all storage accounts in subscription
    $StorageAccounts = Get-AzStorageAccount

    foreach ($sa in $StorageAccounts) {
        
        $RG = $sa.ResourceGroupName
        $SAName = $sa.StorageAccountName
        $Location = $sa.Location
        $SKU = $sa.Sku.Name
        $Kind = $sa.Kind
        $AccessTier = $sa.AccessTier
        
        # Container, File Shares, Tables, Queues Count
        $ctx = $sa.Context
        
        $ContainerCount = (Get-AzStorageContainer -Context $ctx -ErrorAction SilentlyContinue).Count
        $BlobCount = (Get-AzStorageBlob -Container (Get-AzStorageContainer -Context $ctx).Name -Context $ctx -ErrorAction SilentlyContinue).Count
        $FileShareCount = (Get-AzStorageShare -Context $ctx -ErrorAction SilentlyContinue).Count
        $TableCount = (Get-AzStorageTable -Context $ctx -ErrorAction SilentlyContinue).Count
        $QueueCount = (Get-AzStorageQueue -Context $ctx -ErrorAction SilentlyContinue).Count

        # Capacity (Resource Graph)
        $CapacityQuery = @"
resources
| where type =~ 'microsoft.storage/storageaccounts/blobServices'
| extend cap = properties | extend capacity=cap.usage | extend name = name
| project storageAccount=split(name, '/')[0], used=cap.usage, allocated=cap.quota
"@

        $CapResult = Search-AzGraph -Query $CapacityQuery -Subscription $Sub | Where-Object { $_.storageAccount -eq $SAName }

        $UsedGB = [math]::Round(($CapResult.used / 1024 / 1024 / 1024), 2)
        $AllocatedGB = [math]::Round(($CapResult.allocated / 1024 / 1024 / 1024), 2)

        if ($AllocatedGB -gt 0) {
            $UtilPercent = [math]::Round(($UsedGB / $AllocatedGB) * 100, 2)
        } else {
            $UtilPercent = 0
        }

        # Metrics (Last 24 hours)
        $Metrics = Get-AzMetric -ResourceId $sa.Id `
            -MetricName "Transactions","Availability","SuccessE2ELatency","SuccessServerLatency","Ingress","Egress" `
            -TimeGrain 01:00:00 -DetailedOutput

        $Transactions = ($Metrics | Where-Object {$_.Name.Value -eq "Transactions"}).Total
        $Availability = ($Metrics | Where-Object {$_.Name.Value -eq "Availability"}).Average
        $SuccessE2E = ($Metrics | Where-Object {$_.Name.Value -eq "SuccessE2ELatency"}).Average
        $SuccessServer = ($Metrics | Where-Object {$_.Name.Value -eq "SuccessServerLatency"}).Average
        $IngressGB = [math]::Round(( ($Metrics | Where-Object {$_.Name.Value -eq "Ingress"}).Total ) / 1024 /1024 /1024,2)
        $EgressGB = [math]::Round(( ($Metrics | Where-Object {$_.Name.Value -eq "Egress"}).Total ) / 1024 /1024 /1024,2)

        # Add to output
        $Result += [PSCustomObject]@{
            Timestamp               = (Get-Date)
            Subscription            = $Sub
            ResourceGroup           = $RG
            StorageAccount          = $SAName
            Location                = $Location
            SKU                     = $SKU
            Kind                    = $Kind
            AccessTier              = $AccessTier
            ContainerCount          = $ContainerCount
            BlobCount               = $BlobCount
            FileShareCount          = $FileShareCount
            TableCount              = $TableCount
            QueueCount              = $QueueCount

            UsedCapacityGB          = $UsedGB
            AllocatedCapacityGB     = $AllocatedGB
            UtilizationPercent      = $UtilPercent

            Transactions            = $Transactions
            SuccessE2ELatencyMs     = $SuccessE2E
            SuccessServerLatencyMs  = $SuccessServer
            AvailabilityPercent     = $Availability

            TotalIngressGB          = $IngressGB
            TotalEgressGB           = $EgressGB

            BlobCapacityGB          = $AllocatedGB     # Can refine per-service if required
            FileShareCapacityGB     = "NA"
            TableCapacityGB         = "NA"
            QueueCapacityGB         = "NA"
        }
    }
}

# Export final report
$Result | Export-Csv -Path $OutputCSV -NoTypeInformation

Write-Host "Report generated: $OutputCSV" -ForegroundColor Green
