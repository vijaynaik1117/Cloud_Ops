<#
===================================================================================
 Azure Storage Full Utilization Report (Parallel Version)
-----------------------------------------------------------------------------------
 - Reads subscriptions from subscription_List.xlsx (Column: SubscriptionId)
 - Scans all storage accounts (Containers, Blobs, FileShares, Tables, Queues)
 - Fetches Used Capacity (Azure Metrics)
 - Calculates utilization %
 - Runs parallel across subscriptions (PowerShell 7+)
 - Crash-safe: Saves results after each storage account to CSV
===================================================================================
#>

# ==== Prerequisites ====
# Run once before first use:
# Install-Module -Name Az -Force
# Install-Module -Name ImportExcel -Force

Import-Module Az -ErrorAction SilentlyContinue
Import-Module ImportExcel -ErrorAction SilentlyContinue

$ErrorActionPreference = "SilentlyContinue"
$ProgressPreference = "SilentlyContinue"

# ==== File Config ====
$inputExcel = "C:\Scripts\subscription_List.xlsx"
$reportDir = "C:\Reports"
$reportFile = "$reportDir\AzureStorageUtilizationReport.csv"
$tempFile = "$reportDir\AzureStorageUtilizationReport_temp.csv"

# ==== Ensure output directory ====
if (!(Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }

# ==== CSV Header ====
if (!(Test-Path $tempFile)) {
    "Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent" |
        Out-File $tempFile -Encoding UTF8
}

# ==== Read Subscriptions from Excel ====
Write-Host "`n📘 Reading subscription list from Excel..." -ForegroundColor Cyan
$subsList = Import-Excel -Path $inputExcel

if (-not $subsList) {
    Write-Host "❌ No subscriptions found in $inputExcel. Ensure it has 'SubscriptionId' column." -ForegroundColor Red
    exit
}

# ==== Azure Login ====
Write-Host "`n🔐 Logging in to Azure..." -ForegroundColor Cyan
Connect-AzAccount -UseDeviceAuthentication | Out-Null

# ==== Parallel Processing ====
$throttle = 5  # Number of subscriptions to process simultaneously

$subsList | ForEach-Object -Parallel {
    param($tempFile, $reportFile)

    Import-Module Az.Accounts -ErrorAction SilentlyContinue
    Import-Module Az.Storage -ErrorAction SilentlyContinue
    Import-Module Az.Monitor -ErrorAction SilentlyContinue

    $subId = $_.SubscriptionId
    if (-not $subId) { return }

    try {
        Set-AzContext -SubscriptionId $subId -ErrorAction Stop | Out-Null
        Write-Host "`n📦 Processing Subscription: $subId" -ForegroundColor Cyan

        $accounts = Get-AzStorageAccount
        foreach ($acc in $accounts) {
            try {
                $ctx = $acc.Context

                # --- Initialize Counters ---
                $containerCount = 0
                $blobCount = 0
                $fileShareCount = 0
                $tableCount = 0
                $queueCount = 0

                # --- Containers & Blobs ---
                $containers = Get-AzStorageContainer -Context $ctx -ErrorAction SilentlyContinue
                if ($containers) {
                    $containerCount = $containers.Count
                    foreach ($c in $containers) {
                        $blobs = Get-AzStorageBlob -Container $c.Name -Context $ctx -ErrorAction SilentlyContinue
                        if ($blobs) { $blobCount += $blobs.Count }
                    }
                }

                # --- File Shares ---
                $fileShares = Get-AzStorageShare -Context $ctx -ErrorAction SilentlyContinue
                if ($fileShares) { $fileShareCount = $fileShares.Count }

                # --- Tables ---
                $tables = Get-AzStorageTable -Context $ctx -ErrorAction SilentlyContinue
                if ($tables) { $tableCount = $tables.Count }

                # --- Queues ---
                $queues = Get-AzStorageQueue -Context $ctx -ErrorAction SilentlyContinue
                if ($queues) { $queueCount = $queues.Count }

                # --- Used Capacity ---
                $usedGB = 0
                try {
                    $metric = Get-AzMetric -ResourceId $acc.Id -MetricName "UsedCapacity" -ErrorAction Stop
                    $latest = $metric.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1
                    if ($latest.Average) {
                        $usedGB = [math]::Round($latest.Average / 1GB, 2)
                    }
                } catch {
                    Write-Warning "⚠️ No metrics for $($acc.StorageAccountName)"
                }

                # --- Allocated Capacity ---
                $sku = $acc.Sku.Name
                switch -Wildcard ($sku) {
                    "*Standard*" { $allocGB = 5120 }
                    "*Premium*" { $allocGB = 1024 }
                    Default { $allocGB = 5120 }
                }

                # --- Utilization ---
                $utilization = if ($allocGB -and $allocGB -ne 0) {
                    [math]::Round(($usedGB / $allocGB) * 100, 2)
                } else { 0 }

                # --- Save Row ---
                $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                $line = "$timestamp,$subId,$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$($acc.Sku.Name),$($acc.Kind),$($acc.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$utilization"

                # --- Thread-safe write ---
                $mutex = New-Object System.Threading.Mutex($false, "Global\AzReportWriteLock")
                $mutex.WaitOne()
                try {
                    Add-Content -Path $tempFile -Value $line
                    Copy-Item $tempFile $reportFile -Force
                }
                finally {
                    $mutex.ReleaseMutex()
                }
            }
            catch {
                Write-Warning "⚠️ Error processing storage account: $($acc.StorageAccountName)"
            }
        }
    }
    catch {
        Write-Warning "⚠️ Subscription failed: $subId"
    }

} -ThrottleLimit $throttle -ArgumentList $tempFile, $reportFile

Write-Host "`n✅ All subscriptions processed!" -ForegroundColor Green
Write-Host "📁 Report: $reportFile"
