<#
.SYNOPSIS
Azure Storage 3-Month Growth + Performance Report (Crash-Safe)
.DESCRIPTION
Collects storage account properties, service counts, metrics, calculates 3-month growth, and flags accounts >300GB growth.
#>

$ErrorActionPreference = "SilentlyContinue"
$ProgressPreference = "SilentlyContinue"

# ==== Config ====
$reportDir = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Reports"
$tempFile = "$reportDir\AzureStorageGrowth_temp.csv"
$reportFile = "$reportDir\AzureStorageGrowthReport.csv"
$logFile = "$reportDir\AzureStorageGrowthReport.log"
$growthThresholdGB = 300

# Ensure output directory exists
if (!(Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }

# CSV header
if (!(Test-Path $tempFile)) {
    "Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent,Growth3MonthGB,Flagged" |
        Out-File $tempFile -Encoding UTF8
}

# ==== Azure login ====
Write-Host "`n🔐 Logging in to Azure..." -ForegroundColor Cyan
Connect-AzAccount -UseDeviceAuthentication | Out-Null
$subs = Get-AzSubscription

foreach ($sub in $subs) {
    Write-Host "`n📦 Subscription: $($sub.Name)" -ForegroundColor Cyan
    Set-AzContext -SubscriptionId $sub.Id | Out-Null

    $accounts = Get-AzStorageAccount
    foreach ($acc in $accounts) {

        # Resume capability: skip already processed accounts
        $processed = Select-String -Path $tempFile -Pattern "$($acc.StorageAccountName)" -Quiet
        if ($processed) { Write-Host "   → Skipping: $($acc.StorageAccountName)"; continue }

        try {
            Write-Host "   → Processing: $($acc.StorageAccountName)" -ForegroundColor Yellow
            $ctx = $acc.Context

            # --- Initialize counters ---
            $containerCount = 0; $blobCount = 0; $fileShareCount = 0
            $tableCount = 0; $queueCount = 0; $usedGB = 0
            $allocatedGB = 0; $transactions = 0; $e2eLatency = 0
            $serverLatency = 0; $availability = 0; $growth3Month = 0; $flagged = "No"

            # --- Containers & Blobs ---
            try {
                $containers = Get-AzStorageContainer -Context $ctx
                $containerCount = $containers.Count
                foreach ($c in $containers) { $blobCount += (Get-AzStorageBlob -Container $c.Name -Context $ctx).Count }
            } catch { Write-Warning "     ⚠️ Container/Blob error" }

            # --- File Shares ---
            try { $fileShareCount = (Get-AzStorageShare -Context $ctx).Count } catch { Write-Warning "     ⚠️ FileShare error" }

            # --- Tables ---
            try { $tableCount = (Get-AzStorageTable -Context $ctx).Count } catch { Write-Warning "     ⚠️ Table error" }

            # --- Queues ---
            try { $queueCount = (Get-AzStorageQueue -Context $ctx).Count } catch { Write-Warning "     ⚠️ Queue error" }

            # --- Metrics (UsedCapacity + Transactions) ---
            try {
                $metricNames = @("UsedCapacity","Transactions")
                $metrics = Get-AzMetric -ResourceId $acc.Id `
                    -MetricName $metricNames `
                    -TimeGrain (New-TimeSpan -Minutes 5) `
                    -StartTime (Get-Date).AddDays(-1) `
                    -EndTime (Get-Date) `
                    -MetricNamespace "Microsoft.Storage/storageAccounts"

                foreach ($m in $metrics) {
                    $latest = ($m.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1)
                    switch ($m.Name.Value) {
                        "UsedCapacity" { $usedGB = [math]::Round($latest.Average / 1GB,2) }
                        "Transactions" { $transactions = [math]::Round($latest.Total,0) }
                    }
                }
            } catch { Add-Content $logFile "$(Get-Date) [WARN] Metrics not available for $($acc.StorageAccountName)" }

            # --- Blob Service Metrics (Latency & Availability) ---
            try {
                $blobResourceId = "$($acc.Id)/blobServices/default"
                $blobMetrics = Get-AzMetric -ResourceId $blobResourceId `
                    -MetricName @("SuccessE2ELatency","SuccessServerLatency","Availability") `
                    -TimeGrain (New-TimeSpan -Minutes 5) `
                    -StartTime (Get-Date).AddDays(-1) `
                    -EndTime (Get-Date) `
                    -MetricNamespace "Microsoft.Storage/storageAccounts"

                foreach ($m in $blobMetrics) {
                    $latest = ($m.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1)
                    switch ($m.Name.Value) {
                        "SuccessE2ELatency" { $e2eLatency = [math]::Round($latest.Average,2) }
                        "SuccessServerLatency" { $serverLatency = [math]::Round($latest.Average,2) }
                        "Availability" { $availability = [math]::Round($latest.Average,2) }
                    }
                }
            } catch { Add-Content $logFile "$(Get-Date) [WARN] Blob service metrics not available for $($acc.StorageAccountName)" }

            # --- Allocated Capacity based on SKU ---
            switch -Wildcard ($acc.Sku.Name) {
                "*Standard*" { $allocatedGB = 5120 }
                "*Premium*"  { $allocatedGB = 1024 }
                default      { $allocatedGB = 5120 }
            }

            # --- Utilization % ---
            $utilization = if ($allocatedGB -gt 0) { [math]::Round(($usedGB / $allocatedGB)*100,2) } else { 0 }

            # --- 3-Month Growth ---
            try {
                $pastMetric = Get-AzMetric -ResourceId $acc.Id `
                    -MetricName "UsedCapacity" `
                    -StartTime (Get-Date).AddMonths(-3) `
                    -EndTime (Get-Date).AddMonths(-3).AddDays(1) `
                    -TimeGrain (New-TimeSpan -Days 1) `
                    -MetricNamespace "Microsoft.Storage/storageAccounts"

                if ($pastMetric.Data.Count -gt 0) {
                    $pastUsed = ($pastMetric.Data | Select-Object -First 1).Average
                    $pastGB = [math]::Round($pastUsed / 1GB, 2)
                    $growth3Month = [math]::Round($usedGB - $pastGB, 2)
                    if ($growth3Month -ge $growthThresholdGB) { $flagged = "Yes" }
                }
            } catch { Add-Content $logFile "$(Get-Date) [WARN] 3-month growth not available for $($acc.StorageAccountName)" }

            # --- Write CSV row ---
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$($acc.Sku.Name),$($acc.Kind),$($acc.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocatedGB,$utilization,$transactions,$e2eLatency,$serverLatency,$availability,$growth3Month,$flagged" |
                Out-File $tempFile -Append -Encoding UTF8

            # Backup temp to final report
            Copy-Item $tempFile $reportFile -Force
        }
        catch {
            Add-Content $logFile "$(Get-Date) [ERROR] Failed on $($acc.StorageAccountName): $_"
            Write-Warning "     ⚠️ Error on $($acc.StorageAccountName)"
        }
    }
}

Write-Host "`n✅ Azure Storage 3-Month Growth Report generated!" -ForegroundColor Green
Write-Host "📁 CSV: $reportFile"
Write-Host "🪵 Log: $logFile"
