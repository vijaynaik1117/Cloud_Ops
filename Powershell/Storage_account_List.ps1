<#
Storage Account Inventory + Utilization Report (Multi-Subscription)
PARALLEL REPORT + RESUME VERSION
------------------------------------------------------------------
INPUT:
- Input file with a column "Subscription" or "SUBSCRIPTION"
  - CSV or XLSX:
    - If .xlsx and ImportExcel available -> Import-Excel
    - Else -> Import-Csv

OUTPUT:
- CSV written INCREMENTALLY (one row per storage account as processed)
- If the output file already exists:
  - Previously processed rows are detected
  - Those storage accounts are SKIPPED (resume mode)

COLUMNS:
Timestamp, SubscriptionName, SubscriptionId, ResourceGroup, StorageAccountName,
Location, SKU, Kind, AccessTier, ProvisioningState, PrimaryLocation,
SecondaryLocation, ContainerCount, BlobCount, FileShareCount, TableCount,
QueueCount, UsedCapacityGB, AvailableGB, UtilizationPercent, TotalIngressGB,
TotalEgressGB, TransactionCount, SuccessE2ELatencyMs, SuccessServerLatencyMs,
AvailabilityPercent, BlobCapacityGB, FileShareCapacityGB, TableCapacityGB,
QueueCapacityGB, LastModified, ErrorDetails

USAGE:
  Connect-AzAccount
  .\Storage_Inventory_Report_Parallel.ps1 -InputPath "C:\AzureReports\subs.xlsx"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$InputPath = "C:\StorageReports\Subscriptionlist.xlsx",

    [string]$OutputFolder = "C:\StorageReports",

    [int]$DaysBack = 1,   # metrics lookback window (days)
    [string]$OutputFileName = $null  # optional: custom fixed output name
)

# ------------------------- Helper: load input file -------------------------
function Import-SubscriptionList {
    param(
        [string]$Path
    )

    if (-not (Test-Path -Path $Path)) {
        throw "Input file not found: $Path"
    }

    $ext = [System.IO.Path]::GetExtension($Path).ToLowerInvariant()

    if ($ext -eq ".xlsx" -or $ext -eq ".xls") {
        # Try ImportExcel module
        if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
            throw "Input is Excel but ImportExcel module is not installed. Run: Install-Module ImportExcel -Scope CurrentUser"
        }
        Import-Module ImportExcel -ErrorAction Stop
        $rows = Import-Excel -Path $Path
    }
    else {
        $rows = Import-Csv -Path $Path
    }

    if (-not $rows -or $rows.Count -eq 0) {
        throw "Input file has no rows: $Path"
    }

    return $rows
}

# ------------------------- Helper: latest metric value ----------------------
function Get-LatestMetricValue {
    param(
        [hashtable]$MetricHash,
        [string]$MetricName
    )

    if (-not $MetricHash.ContainsKey($MetricName)) { return $null }

    $m = $MetricHash[$MetricName]
    if (-not $m -or -not $m.Data) { return $null }

    $data = $m.Data | Sort-Object TimeStamp
    if (-not $data -or $data.Count -eq 0) { return $null }

    $last = $data[-1]
    if ($last.Average -ne $null) { return $last.Average }
    elseif ($last.Total -ne $null) { return $last.Total }
    elseif ($last.Maximum -ne $null) { return $last.Maximum }
    else { return $null }
}

# ------------------------- Initial checks -----------------------------------
$ctx = Get-AzContext -ErrorAction SilentlyContinue
if (-not $ctx) {
    throw "No Azure context found. Please run Connect-AzAccount first."
}

if (-not (Test-Path -Path $OutputFolder)) {
    New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
}

if (-not $OutputFileName) {
    $timestamp     = Get-Date -Format "yyyyMMdd_HHmmss"
    $OutputFileName = "StorageInventory_${timestamp}.csv"
}

$OutputCsvPath = Join-Path $OutputFolder $OutputFileName

Write-Host "Input file : $InputPath"
Write-Host "Output file: $OutputCsvPath"
Write-Host ""

# ------------------------- Import subscriptions -----------------------------
$inputRows = Import-SubscriptionList -Path $InputPath

# Normalize subscription list (remove blanks, duplicates)
$subscriptionValues = $inputRows | ForEach-Object {
    $_.Subscription ?? $_.SUBSCRIPTION
} | Where-Object { $_ -and $_.ToString().Trim() -ne "" } | Select-Object -Unique

if (-not $subscriptionValues -or $subscriptionValues.Count -eq 0) {
    throw "No valid 'Subscription' values found in input."
}

Write-Host ("Total subscriptions to process: {0}" -f $subscriptionValues.Count)

# ------------------------- Prepare output + resume --------------------------
# HashSet of processed keys: "SubscriptionId|ResourceGroup|StorageAccountName"
$processedKeys = [System.Collections.Generic.HashSet[string]]::new()

if (Test-Path -Path $OutputCsvPath) {
    Write-Host "Existing output found. RESUME mode enabled. Loading processed rows..."
    try {
        $existing = Import-Csv -Path $OutputCsvPath
        foreach ($row in $existing) {
            if ($row.SubscriptionId -and $row.ResourceGroup -and $row.StorageAccountName) {
                $key = "{0}|{1}|{2}" -f $row.SubscriptionId, $row.ResourceGroup, $row.StorageAccountName
                $processedKeys.Add($key) | Out-Null
            }
        }
        Write-Host ("  Found {0} previously processed storage accounts." -f $processedKeys.Count)
    } catch {
        Write-Warning "Failed to import existing output for resume: $($_.Exception.Message)"
    }
}
else {
    # Create header row in new file
    [PSCustomObject]@{
        Timestamp              = ""
        SubscriptionName       = ""
        SubscriptionId         = ""
        ResourceGroup          = ""
        StorageAccountName     = ""
        Location               = ""
        SKU                    = ""
        Kind                   = ""
        AccessTier             = ""
        ProvisioningState      = ""
        PrimaryLocation        = ""
        SecondaryLocation      = ""
        ContainerCount         = ""
        BlobCount              = ""
        FileShareCount         = ""
        TableCount             = ""
        QueueCount             = ""
        UsedCapacityGB         = ""
        AvailableGB            = ""
        UtilizationPercent     = ""
        TotalIngressGB         = ""
        TotalEgressGB          = ""
        TransactionCount       = ""
        SuccessE2ELatencyMs    = ""
        SuccessServerLatencyMs = ""
        AvailabilityPercent    = ""
        BlobCapacityGB         = ""
        FileShareCapacityGB    = ""
        TableCapacityGB        = ""
        QueueCapacityGB        = ""
        LastModified           = ""
        ErrorDetails           = ""
    } | Export-Csv -Path $OutputCsvPath -NoTypeInformation
}

# ------------------------- Metric names & time window ----------------------
$metricNames = @(
    "UsedCapacity",
    "Ingress",
    "Egress",
    "Transactions",
    "SuccessE2ELatency",
    "SuccessServerLatency",
    "Availability",
    "BlobCapacity",
    "FileCapacity",
    "TableCapacity",
    "QueueCapacity"
)

$endTime   = Get-Date
$startTime = $endTime.AddDays(-1 * [math]::Abs($DaysBack))
$timeGrain = [TimeSpan]::FromHours(1)   # 1-hour grain; adjust if needed

# ------------------------- Process each subscription -----------------------
$subIndex = 0

foreach ($subVal in $subscriptionValues) {
    $subIndex++
    Write-Host ""
    Write-Host ("[{0}/{1}] Processing subscription: {2}" -f $subIndex, $subscriptionValues.Count, $subVal)

    # Resolve subscription (by Id or Name)
    $sub = $null
    try {
        $sub = Get-AzSubscription -SubscriptionId $subVal -ErrorAction Stop
    } catch {
        try {
            $sub = Get-AzSubscription -SubscriptionName $subVal -ErrorAction Stop
        } catch {
            Write-Warning ("  Could not resolve subscription '{0}'. Skipping." -f $subVal)
            continue
        }
    }

    try {
        Set-AzContext -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null
    } catch {
        Write-Warning ("  Failed to set context for subscription '{0}': {1}" -f $subVal, $_.Exception.Message)
        continue
    }

    $subscriptionName = $sub.Name
    $subscriptionId   = $sub.Id

    # Get all storage accounts in this subscription
    $storageAccounts = @()
    try {
        $storageAccounts = Get-AzStorageAccount -ErrorAction Stop
    } catch {
        Write-Warning ("  Failed to list storage accounts for subscription '{0}': {1}" -f $subscriptionName, $_.Exception.Message)
        continue
    }

    if (-not $storageAccounts -or $storageAccounts.Count -eq 0) {
        Write-Host ("  No storage accounts found in subscription '{0}'." -f $subscriptionName)
        continue
    }

    Write-Host ("  Found {0} storage accounts." -f $storageAccounts.Count)

    $saIndex = 0
    foreach ($sa in $storageAccounts) {
        $saIndex++
        $saKey = "{0}|{1}|{2}" -f $subscriptionId, $sa.ResourceGroupName, $sa.StorageAccountName

        if ($processedKeys.Contains($saKey)) {
            Write-Host ("    [{0}/{1}] Storage account: {2} (already processed, skipping)" -f $saIndex, $storageAccounts.Count, $sa.StorageAccountName)
            continue
        }

        Write-Host ("    [{0}/{1}] Storage account: {2}" -f $saIndex, $storageAccounts.Count, $sa.StorageAccountName)

        $now         = Get-Date
        $errorDetail = $null

        $containerCount  = $null
        $blobCount       = $null
        $fileShareCount  = $null
        $tableCount      = $null
        $queueCount      = $null

        $usedCapacityGB         = $null
        $availableGB            = $null
        $utilizationPercent     = $null
        $totalIngressGB         = $null
        $totalEgressGB          = $null
        $transactionCount       = $null
        $successE2ELatencyMs    = $null
        $successServerLatencyMs = $null
        $availabilityPercent    = $null
        $blobCapacityGB         = $null
        $fileCapacityGB         = $null
        $tableCapacityGB        = $null
        $queueCapacityGB        = $null
        $lastModified           = $null

        # -------------------- Get data plane counts ------------------------
        try {
            $ctx = $sa.Context

            # Containers & blobs
            $containers = Get-AzStorageContainer -Context $ctx -ErrorAction Stop
            $containerCount = $containers.Count

            $blobCount = 0
            foreach ($c in $containers) {
                $blobs = Get-AzStorageBlob -Container $c.Name -Context $ctx -ErrorAction SilentlyContinue
                if ($blobs) {
                    $blobCount += $blobs.Count
                }
            }

            # File shares
            $shares = Get-AzStorageShare -Context $ctx -ErrorAction SilentlyContinue
            $fileShareCount = $shares ? $shares.Count : 0

            # Queues
            $queues = Get-AzStorageQueue -Context $ctx -ErrorAction SilentlyContinue
            $queueCount = $queues ? $queues.Count : 0

            # Tables
            try {
                $tables = Get-AzStorageTable -Context $ctx -ErrorAction Stop
                $tableCount = $tables.Count
            } catch {
                $tableCount = $null
            }
        } catch {
            $errorDetail = "Error querying containers/blobs/shares/queues/tables: $($_.Exception.Message)"
        }

        # -------------------- Get metrics from Azure Monitor ----------------
        $metricsByName = @{}
        try {
            $metrics = Get-AzMetric -ResourceId $sa.Id `
                                    -MetricName $metricNames `
                                    -TimeGrain $timeGrain `
                                    -StartTime $startTime `
                                    -EndTime $endTime `
                                    -DetailedOutput -ErrorAction Stop

            foreach ($m in $metrics) {
                $metricsByName[$m.Name.Value] = $m
            }

            $usedBytes          = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "UsedCapacity"
            $ingressBytes       = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "Ingress"
            $egressBytes        = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "Egress"
            $transactions       = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "Transactions"
            $e2eLatency         = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "SuccessE2ELatency"
            $serverLatency      = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "SuccessServerLatency"
            $availability       = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "Availability"
            $blobCapacityBytes  = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "BlobCapacity"
            $fileCapacityBytes  = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "FileCapacity"
            $tableCapacityBytes = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "TableCapacity"
            $queueCapacityBytes = Get-LatestMetricValue -MetricHash $metricsByName -MetricName "QueueCapacity"

            if ($usedBytes -ne $null)        { $usedCapacityGB     = [math]::Round($usedBytes        / 1GB, 2) }
            if ($ingressBytes -ne $null)     { $totalIngressGB     = [math]::Round($ingressBytes     / 1GB, 2) }
            if ($egressBytes -ne $null)      { $totalEgressGB      = [math]::Round($egressBytes      / 1GB, 2) }
            if ($transactions -ne $null)     { $transactionCount   = [math]::Round($transactions, 2) }
            if ($e2eLatency -ne $null)       { $successE2ELatencyMs    = [math]::Round($e2eLatency, 2) }
            if ($serverLatency -ne $null)    { $successServerLatencyMs = [math]::Round($serverLatency, 2) }
            if ($availability -ne $null)     { $availabilityPercent     = [math]::Round($availability, 4) }

            if ($blobCapacityBytes -ne $null)  { $blobCapacityGB      = [math]::Round($blobCapacityBytes  / 1GB, 2) }
            if ($fileCapacityBytes -ne $null)  { $fileCapacityGB      = [math]::Round($fileCapacityBytes  / 1GB, 2) }
            if ($tableCapacityBytes -ne $null) { $tableCapacityGB     = [math]::Round($tableCapacityBytes / 1GB, 2) }
            if ($queueCapacityBytes -ne $null) { $queueCapacityGB     = [math]::Round($queueCapacityBytes / 1GB, 2) }

            # Total capacity as sum of capacities that are available
            $capacityParts = @()
            if ($blobCapacityGB  -ne $null) { $capacityParts += $blobCapacityGB }
            if ($fileCapacityGB  -ne $null) { $capacityParts += $fileCapacityGB }
            if ($tableCapacityGB -ne $null) { $capacityParts += $tableCapacityGB }
            if ($queueCapacityGB -ne $null) { $capacityParts += $queueCapacityGB }

            if ($capacityParts.Count -gt 0 -and $usedCapacityGB -ne $null) {
                $totalCapacityGB = ($capacityParts | Measure-Object -Sum).Sum
                $availableGB     = [math]::Round([math]::Max($totalCapacityGB - $usedCapacityGB, 0), 2)
                if ($totalCapacityGB -gt 0) {
                    $utilizationPercent = [math]::Round(($usedCapacityGB / $totalCapacityGB) * 100, 2)
                }
            }

            # Last modified approx = timestamp of newest UsedCapacity datapoint
            if ($metricsByName.ContainsKey("UsedCapacity") -and $metricsByName["UsedCapacity"].Data) {
                $lm = $metricsByName["UsedCapacity"].Data | Sort-Object TimeStamp | Select-Object -Last 1
                if ($lm) { $lastModified = $lm.TimeStamp }
            }
        } catch {
            $errMsg = "Error querying metrics: $($_.Exception.Message)"
            if ($errorDetail) { $errorDetail += " | $errMsg" } else { $errorDetail = $errMsg }
        }

        # -------------------- Build output row -----------------------------
        $outObj = [PSCustomObject]@{
            Timestamp              = $now.ToString("s")
            SubscriptionName       = $subscriptionName
            SubscriptionId         = $subscriptionId
            ResourceGroup          = $sa.ResourceGroupName
            StorageAccountName     = $sa.StorageAccountName
            Location               = $sa.Location
            SKU                    = $sa.Sku.Name
            Kind                   = $sa.Kind
            AccessTier             = $sa.AccessTier
            ProvisioningState      = $sa.ProvisioningState
            PrimaryLocation        = $sa.PrimaryLocation
            SecondaryLocation      = $sa.SecondaryLocation
            ContainerCount         = $containerCount
            BlobCount              = $blobCount
            FileShareCount         = $fileShareCount
            TableCount             = $tableCount
            QueueCount             = $queueCount
            UsedCapacityGB         = $usedCapacityGB
            AvailableGB            = $availableGB
            UtilizationPercent     = $utilizationPercent
            TotalIngressGB         = $totalIngressGB
            TotalEgressGB          = $totalEgressGB
            TransactionCount       = $transactionCount
            SuccessE2ELatencyMs    = $successE2ELatencyMs
            SuccessServerLatencyMs = $successServerLatencyMs
            AvailabilityPercent    = $availabilityPercent
            BlobCapacityGB         = $blobCapacityGB
            FileShareCapacityGB    = $fileCapacityGB
            TableCapacityGB        = $tableCapacityGB
            QueueCapacityGB        = $queueCapacityGB
            LastModified           = $lastModified
            ErrorDetails           = $errorDetail
        }

        # Write row immediately (PARALLEL report)
        $outObj | Export-Csv -Path $OutputCsvPath -NoTypeInformation -Append

        # Mark this storage account as processed (for resume)
        $processedKeys.Add($saKey) | Out-Null
    }
}

Write-Host ""
Write-Host "Report written to: $OutputCsvPath"
Write-Host "You can re-run the script; it will SKIP already processed storage accounts."
