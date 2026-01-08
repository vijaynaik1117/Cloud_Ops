<#
===================================================================================
 Azure Storage Full Utilization + Performance Report (Crash-Safe + Resume Support)
-----------------------------------------------------------------------------------
 - Iterates all subscriptions
 - Counts: Containers, Blobs, File Shares, Tables, Queues
 - Fetches Used Capacity + Performance Metrics
 - Maintains a resume-checkpoint file
 - On restart, continues from last processed storage account
===================================================================================
#>

$ErrorActionPreference = "SilentlyContinue"
$ProgressPreference = "SilentlyContinue"

# ==== Config ====
$reportDir  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Storage_Invetory"
$reportFile = "$reportDir\AzureStoragePerfReport.csv"
$tempFile   = "$reportDir\AzureStoragePerfReport_temp.csv"
$logFile    = "$reportDir\AzureStoragePerfReport.log"
$checkpoint = "$reportDir\AzureStoragePerfReport_checkpoint.txt"

# ==== Ensure output directory ====
if (!(Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }

# ==== CSV header ====
if (!(Test-Path $tempFile)) {
    "Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent" |
        Out-File $tempFile -Encoding UTF8
}

# ==== Initialize checkpoint file ====
if (!(Test-Path $checkpoint)) { New-Item -ItemType File -Path $checkpoint | Out-Null }
$CompletedList = Get-Content $checkpoint

# ==== Azure login ====
Write-Host "`n🔐 Logging in to Azure..." -ForegroundColor Cyan
Connect-AzAccount -UseDeviceAuthentication | Out-Null
$subs = Get-AzSubscription

foreach ($sub in $subs) {
    Write-Host "`n📦 Subscription: $($sub.Name)" -ForegroundColor Cyan
    Set-AzContext -SubscriptionId $sub.Id | Out-Null

    $accounts = Get-AzStorageAccount
    foreach ($acc in $accounts) {

        # Build checkpoint key
        $key = "$($sub.Id)|$($acc.ResourceGroupName)|$($acc.StorageAccountName)"

        # === SKIP IF ALREADY PROCESSED ===
        if ($CompletedList -contains $key) {
            Write-Host "   ✔ Skipping (already processed): $($acc.StorageAccountName)" -ForegroundColor DarkGray
            continue
        }

        try {
            Write-Host "   → Processing: $($acc.StorageAccountName)" -ForegroundColor Yellow
            $ctx = $acc.Context

            # --- Initialize Counters ---
            $containerCount = 0; $blobCount = 0; $fileShareCount = 0
            $tableCount = 0; $queueCount = 0; $usedGB = 0
            $transactions = 0; $e2eLatency = 0; $serverLatency = 0; $availability = 0

            # --- Containers & Blobs ---
            try {
                $containers = Get-AzStorageContainer -Context $ctx
                $containerCount = $containers.Count
                foreach ($container in $containers) {
                    $blobs = Get-AzStorageBlob -Container $container.Name -Context $ctx
                    $blobCount += $blobs.Count
                }
            } catch { }

            # --- File Shares ---
            try {
                $fileShares = Get-AzStorageShare -Context $ctx
                $fileShareCount = $fileShares.Count
            } catch { }

            # --- Tables ---
            try {
                $tables = Get-AzStorageTable -Context $ctx
                $tableCount = $tables.Count
            } catch { }

            # --- Queues ---
            try {
                $queues = Get-AzStorageQueue -Context $ctx
                $queueCount = $queues.Count
            } catch { }

            # --- Capacity & Performance Metrics ---
            try {
                $metricNames = @("UsedCapacity", "Transactions", "SuccessE2ELatency", "SuccessServerLatency", "Availability")
                $metrics = Get-AzMetric -ResourceId $acc.Id -MetricName $metricNames -ErrorAction Stop

                foreach ($m in $metrics) {
                    $latest = $m.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1

                    switch ($m.Name.Value) {
                        "UsedCapacity" { 
                            if ($latest.Average) { $usedGB = [math]::Round($latest.Average / 1GB, 2) } 
                            elseif ($latest.Total) { $usedGB = [math]::Round($latest.Total / 1GB, 2) } 
                        }
                        "Transactions" { $transactions = [math]::Round($latest.Total, 0) }
                        "SuccessE2ELatency" { $e2eLatency = [math]::Round($latest.Average, 2) }
                        "SuccessServerLatency" { $serverLatency = [math]::Round($latest.Average, 2) }
                        "Availability" { $availability = [math]::Round($latest.Average, 2) }
                    }
                }
            } catch {
                Add-Content $logFile "$(Get-Date) [WARN] Metrics not available for $($acc.StorageAccountName)"
            }

            # --- Allocated Capacity (based on SKU) ---
            $sku = $acc.Sku.Name
            switch -Wildcard ($sku) {
                "*Standard*" { $allocGB = 5120 }
                "*Premium*"  { $allocGB = 1024 }
                default      { $allocGB = 5120 }
            }

            # --- Utilization % ---
            $utilization = if ($allocGB -gt 0) { [math]::Round(($usedGB / $allocGB) * 100, 2) } else { 0 }

            # --- Save Row ---
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$sku,$($acc.Kind),$($acc.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$utilization,$transactions,$e2eLatency,$serverLatency,$availability" |
                Out-File $tempFile -Append -Encoding UTF8

            # --- Backup Progress ---
            Copy-Item $tempFile $reportFile -Force

            # === WRITE CHECKPOINT ===
            Add-Content -Path $checkpoint -Value $key
            $CompletedList += $key

        }
        catch {
            Add-Content $logFile "$(Get-Date) [ERROR] Failed on $($acc.StorageAccountName): $_"
        }
    }
}

Write-Host "`n✅ Storage report completed with resume support!" -ForegroundColor Green
Write-Host "📁 Report: $reportFile"
Write-Host "🪵 Log: $logFile"
Write-Host "⏩ Resume checkpoint: $checkpoint"
