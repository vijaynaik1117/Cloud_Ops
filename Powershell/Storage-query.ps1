# Define the date range for metrics (e.g., last 7 days)
$startTime = (Get-Date).AddDays(-7)
$endTime = Get-Date

# List all storage accounts in the subscription
$storageAccounts = Get-AzStorageAccount

$report = @()

foreach ($account in $storageAccounts) {
    $resourceId = $account.Id
    $accountName = $account.StorageAccountName
    $resourceGroupName = $account.ResourceGroupName

    Write-Host "Processing storage account: $accountName" -ForegroundColor Green

    # --- Fetch Capacity/Allocation Metrics ---
    # Metrics are in bytes, convert to GB for readability
    $capacityMetric = Get-AzMetric -ResourceId $resourceId -MetricName "UsedCapacity" -StartTime $startTime -EndTime $endTime -Interval 24:00:00 -AggregationType Average
    $usedCapacityGB = if ($capacityMetric.Data[0]) { ($capacityMetric.Data[-1].Average / 1024 / 1024 / 1024).ToString("N2") } else { "N/A" }

    # --- Fetch Performance Metrics (e.g., Ingress/Egress, Transactions) ---
    # Ingress and Egress metrics are also in bytes, convert to GB
    $ingresMetric = Get-AzMetric -ResourceId $resourceId -MetricName "Ingress" -StartTime $startTime -EndTime $endTime -Interval 24:00:00 -AggregationType Total
    $totalIngressGB = if ($ingresMetric.Data[0]) { ($ingresMetric.Data[-1].Total / 1024 / 1024 / 1024).ToString("N2") } else { "N/A" }
    
    $egressMetric = Get-AzMetric -ResourceId $resourceId -MetricName "Egress" -StartTime $startTime -EndTime $endTime -Interval 24:00:00 -AggregationType Total
    $totalEgressGB = if ($egressMetric.Data[0]) { ($egressMetric.Data[-1].Total / 1024 / 1024 / 1024).ToString("N2") } else { "N/A" }

    # Transactions count
    $transactionsMetric = Get-AzMetric -ResourceId $resourceId -MetricName "Transactions" -StartTime $startTime -EndTime $endTime -Interval 24:00:00 -AggregationType Total
    $totalTransactions = if ($transactionsMetric.Data[0]) { $transactionsMetric.Data[-1].Total } else { "N/A" }

    # --- Fetch Inventory Details (Blob, Queue, Table Counts) ---
    $ctx = $account.Context
    $blobContainerCount = (Get-AzStorageContainer -Context $ctx).Count
    # Note: Listing all blobs/queues/tables and counting entities can be slow for large accounts.
    # The below metrics provide counts directly if Storage Analytics are enabled (classic metrics are being deprecated in favor of Azure Monitor metrics)
    $blobCountMetric = Get-AzMetric -ResourceId $resourceId -MetricName "BlobCount" -StartTime $startTime -EndTime $endTime -Interval 24:00:00 -AggregationType Average
    $blobCount = if ($blobCountMetric.Data[0]) { $blobCountMetric.Data[-1].Average } else { "N/A" }

    $queueCount = (Get-AzStorageQueue -Context $ctx).Count
    $tableCount = (Get-AzStorageTable -Context $ctx).Count


    # Create a custom object for the report
    $obj = [PSCustomObject]@{
        "Account Name"           = $accountName
        "Resource Group"         = $resourceGroupName
        "Location"               = $account.Location
        "Used Capacity (GB)"     = $usedCapacityGB
        "Total Ingress (GB)"     = $totalIngressGB
        "Total Egress (GB)"      = $totalEgressGB
        "Total Transactions"     = $totalTransactions
        "Containers Count"       = $blobContainerCount
        "Estimated Total Blobs"  = $blobCount
        "Queues Count"           = $queueCount
        "Tables Count"           = $tableCount
    }
    $report += $obj
}

# Output the results to console and CSV file
$report | Format-Table
$report | Export-Csv -Path "StorageAccountDetailsReport.csv" -NoTypeInformation
Write-Host "Report generated and saved to StorageAccountDetailsReport.csv" -ForegroundColor Green
