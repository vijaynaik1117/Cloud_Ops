<#
===================================================================================
 Azure Storage Full Utilization Report (From Excel Subscription List)
-----------------------------------------------------------------------------------
 - Reads subscriptions from subscription_List.xlsx (Column Header: SubscriptionId)
 - Reports: Containers, Blobs, File Shares, Tables, Queues
 - Fetches Used Capacity (from Azure Metrics)
 - Calculates utilization %
 - Saves continuously to CSV (crash-safe)
===================================================================================
#>

# ==== Prerequisites ====
# Install required modules (run once)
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
"Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent" |
    Out-File $tempFile -Encoding UTF8

# ==== Read Subscriptions from Excel ====
Write-Host "`n📘 Reading subscription list from Excel..." -ForegroundColor Cyan
$subsList = Import-Excel -Path $inputExcel

if (-not $subsList) {
    Write-Host "❌ No subscriptions found in $inputExcel. Please ensure it has a 'SubscriptionId' column." -ForegroundColor Red
    exit
}

# ==== Azure login ====
Write-Host "`n🔐 Logging in to Azure..." -ForegroundColor Cyan
Connect-AzAccount -UseDeviceAuthentication | Out-Null

foreach ($sub in $subsList) {
    try {
        $subId = $sub.SubscriptionId
        if (-not $subId) { continue }

        Write-Host "`n📦 Subscription: $subId" -ForegroundColor Cyan
        Set-AzContext -SubscriptionId $subId | Out-Null

        $accounts = Get-AzStorageAccount
        foreach ($acc in $accounts) {
            try {
                Write-Host "   → Storage Account: $($acc.StorageAccountName)" -ForegroundColor Yellow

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

                # --- Used Capacity (Azure Metric) ---
                $usedGB = 0
                try {
                    $metric = Get-AzMetric -ResourceId $acc.Id -MetricName "UsedCapacity" -ErrorAction Stop
                    $latest = $metric.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1
                    if ($latest.Average) {
                        $usedGB = [math]::Round($latest.Average / 1GB, 2)
                    }
                } catch {
                    Write-Warning "     ⚠️ No metrics found for $($acc.StorageAccountName)"
                }

                # --- Allocated (based on SKU tier) ---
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
                "$timestamp,$subId,$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$($acc.Sku.Name),$($acc.Kind),$($acc.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$utilization" |
                    Out-File $tempFile -Append -Encoding UTF8

                # Backup after each account
                Copy-Item $tempFile $reportFile -Force
            }
            catch {
                Write-Warning "     ⚠️ Error on account: $($acc.StorageAccountName)"
            }
        }
    }
    catch {
        Write-Warning "⚠️ Failed subscription: $($sub.SubscriptionId)"
    }
}

Write-Host "`n✅ Report saved successfully!" -ForegroundColor Green
Write-Host "📁 File: $reportFile"
