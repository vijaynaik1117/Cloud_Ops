<#
===================================================================================
 Azure Storage Full Utilization + Performance Report (Crash-Safe + Resume Support)
-----------------------------------------------------------------------------------
 - Iterates all subscriptions
 - Counts: Containers, Blobs, File Shares, Tables, Queues
 - Fetches Used Capacity + Performance Metrics
 - Maintains a resume-checkpoint file
 - On restart, continues from last processed storage account
 - Added option to skip current account and move to next
 - Added option to continue without prompting
===================================================================================
#>

$ErrorActionPreference = "SilentlyContinue"
$ProgressPreference = "SilentlyContinue"

# ==== Config ====
$reportDir  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Storage_Invetory\get_subsscription_RG_Storage"
$reportFile = "$reportDir\AzureStoragePerfReport.csv"
$tempFile   = "$reportDir\AzureStoragePerfReport_temp.csv"
$logFile    = "$reportDir\AzureStoragePerfReport.log"
$checkpoint = "$reportDir\AzureStoragePerfReport_checkpoint.txt"
$skipFile   = "$reportDir\AzureStoragePerfReport_skipped.txt"

# ==== Ensure output directory ====
if (!(Test-Path $reportDir)) { New-Item -ItemType Directory -Path $reportDir | Out-Null }

# ==== CSV header ====
if (!(Test-Path $tempFile)) {
    "Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent,Status" |
        Out-File $tempFile -Encoding UTF8
}

# ==== Initialize checkpoint files ====
if (!(Test-Path $checkpoint)) { New-Item -ItemType File -Path $checkpoint | Out-Null }
if (!(Test-Path $skipFile)) { New-Item -ItemType File -Path $skipFile | Out-Null }

$CompletedList = Get-Content $checkpoint
$SkippedList = Get-Content $skipFile

# ==== Azure login ====
Write-Host "`n🔐 Logging in to Azure..." -ForegroundColor Cyan
Connect-AzAccount -UseDeviceAuthentication | Out-Null
$subs = Get-AzSubscription

$skipAllMode = $false
$continueWithoutPrompt = $false
$totalProcessed = 0
$totalSkipped = 0

function Show-Menu {
    param($accountName)
    Write-Host "`n" + "=" * 50 -ForegroundColor Cyan
    Write-Host "ACCOUNT: $accountName" -ForegroundColor Yellow
    Write-Host "=" * 50 -ForegroundColor Cyan
    Write-Host "Choose action:" -ForegroundColor White
    Write-Host "  [1] Process this account" -ForegroundColor Green
    Write-Host "  [2] Skip this account" -ForegroundColor Yellow
    Write-Host "  [3] Skip all future accounts" -ForegroundColor Magenta
    Write-Host "  [4] Continue without prompting (auto-process all remaining)" -ForegroundColor Cyan
    Write-Host "  [5] Quit script" -ForegroundColor Red
    $choice = Read-Host "Enter choice (1-5)"
    return $choice
}

:MainLoop foreach ($sub in $subs) {
    Write-Host "`n📦 Subscription: $($sub.Name)" -ForegroundColor Cyan
    Set-AzContext -SubscriptionId $sub.Id | Out-Null

    $accounts = Get-AzStorageAccount
    $accountIndex = 0
    $totalAccounts = $accounts.Count
    
    :AccountLoop foreach ($acc in $accounts) {
        $accountIndex++
        # Build checkpoint key
        $key = "$($sub.Id)|$($acc.ResourceGroupName)|$($acc.StorageAccountName)"

        # === SKIP IF ALREADY PROCESSED ===
        if ($CompletedList -contains $key) {
            Write-Host "[$accountIndex/$totalAccounts] ✔ Already processed: $($acc.StorageAccountName)" -ForegroundColor DarkGray
            $totalProcessed++
            continue AccountLoop
        }

        # === SKIP IF MANUALLY SKIPPED IN PREVIOUS RUN ===
        if ($SkippedList -contains $key) {
            Write-Host "[$accountIndex/$totalAccounts] ⏭️  Manually skipped (previous run): $($acc.StorageAccountName)" -ForegroundColor DarkYellow
            $totalSkipped++
            continue AccountLoop
        }

        # === ASK USER WHAT TO DO WITH THIS ACCOUNT (if not in skip-all or continue-without-prompt mode) ===
        if (-not $skipAllMode -and -not $continueWithoutPrompt) {
            $userChoice = Show-Menu -accountName $acc.StorageAccountName
            
            switch ($userChoice) {
                "2" { # Skip this account
                    Write-Host "   ⏭️  Skipping $($acc.StorageAccountName)..." -ForegroundColor Yellow
                    
                    # Add to skipped list
                    Add-Content -Path $skipFile -Value $key
                    
                    # Add SKIPPED row to CSV
                    $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
                    "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),,,,,,,,,,,,,,,,,,SKIPPED" |
                        Out-File $tempFile -Append -Encoding UTF8
                    Copy-Item $tempFile $reportFile -Force
                    
                    $totalSkipped++
                    Write-Host "   ✅ Moved to next account" -ForegroundColor Green
                    continue AccountLoop
                }
                "3" { # Skip all future accounts
                    Write-Host "   ⏭️  Auto-skip mode enabled for remaining accounts" -ForegroundColor Magenta
                    $skipAllMode = $true
                    # Continue to process this account
                }
                "4" { # Continue without prompting
                    Write-Host "   🔄 Continue without prompting - auto-processing all remaining accounts" -ForegroundColor Cyan
                    $continueWithoutPrompt = $true
                    # Continue to process this account
                }
                "5" { # Quit script
                    Write-Host "`n🛑 Script stopped by user. Progress saved." -ForegroundColor Red
                    Write-Host "📁 Report: $reportFile" -ForegroundColor Cyan
                    Write-Host "⏩ Resume checkpoint: $checkpoint" -ForegroundColor Cyan
                    Write-Host "⏭️  Skipped accounts: $skipFile" -ForegroundColor Cyan
                    break MainLoop
                }
                # "1" or any other key - process the account
            }
        }

        # === PROCESS THE ACCOUNT ===
        if (-not $skipAllMode) {
            Write-Host "[$accountIndex/$totalAccounts] 🔄 Processing: $($acc.StorageAccountName)" -ForegroundColor Green
        } else {
            Write-Host "[$accountIndex/$totalAccounts] ⏭️  Skipping (auto-skip mode): $($acc.StorageAccountName)" -ForegroundColor Magenta
            # Add to skipped list
            Add-Content -Path $skipFile -Value $key
            
            # Add SKIPPED row to CSV
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),,,,,,,,,,,,,,,,,,SKIPPED" |
                Out-File $tempFile -Append -Encoding UTF8
            Copy-Item $tempFile $reportFile -Force
            
            $totalSkipped++
            continue AccountLoop
        }
        
        try {
            $ctx = $acc.Context

            # --- Initialize Counters ---
            $containerCount = 0; $blobCount = 0; $fileShareCount = 0
            $tableCount = 0; $queueCount = 0; $usedGB = 0
            $transactions = 0; $e2eLatency = 0; $serverLatency = 0; $availability = 0
            $status = "SUCCESS"

            # --- Containers & Blobs ---
            Write-Host "      📦 Counting containers..." -NoNewline
            try {
                $containers = Get-AzStorageContainer -Context $ctx -ErrorAction Stop
                $containerCount = $containers.Count
                Write-Host " $containerCount found" -ForegroundColor Green
                
                Write-Host "      📄 Counting blobs..." -NoNewline
                $blobCount = 0
                $containerCounter = 0
                foreach ($container in $containers) {
                    $containerCounter++
                    $blobs = Get-AzStorageBlob -Container $container.Name -Context $ctx -ErrorAction SilentlyContinue
                    $blobCount += $blobs.Count
                }
                Write-Host " $blobCount found" -ForegroundColor Green
            } catch { 
                Write-Host " Error" -ForegroundColor Red
                Add-Content $logFile "$(Get-Date) [WARN] Could not get containers/blobs for $($acc.StorageAccountName)"
            }

            # --- File Shares ---
            Write-Host "      📁 Counting file shares..." -NoNewline
            try {
                $fileShares = Get-AzStorageShare -Context $ctx -ErrorAction Stop
                $fileShareCount = $fileShares.Count
                Write-Host " $fileShareCount found" -ForegroundColor Green
            } catch { 
                Write-Host " Error" -ForegroundColor Red
            }

            # --- Tables ---
            Write-Host "      📊 Counting tables..." -NoNewline
            try {
                $tables = Get-AzStorageTable -Context $ctx -ErrorAction Stop
                $tableCount = $tables.Count
                Write-Host " $tableCount found" -ForegroundColor Green
            } catch { 
                Write-Host " Error" -ForegroundColor Red
            }

            # --- Queues ---
            Write-Host "      📨 Counting queues..." -NoNewline
            try {
                $queues = Get-AzStorageQueue -Context $ctx -ErrorAction Stop
                $queueCount = $queues.Count
                Write-Host " $queueCount found" -ForegroundColor Green
            } catch { 
                Write-Host " Error" -ForegroundColor Red
            }

            # --- Capacity & Performance Metrics ---
            Write-Host "      📈 Fetching metrics..." -NoNewline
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
                        "Transactions" { if ($latest.Total) { $transactions = [math]::Round($latest.Total, 0) } }
                        "SuccessE2ELatency" { if ($latest.Average) { $e2eLatency = [math]::Round($latest.Average, 2) } }
                        "SuccessServerLatency" { if ($latest.Average) { $serverLatency = [math]::Round($latest.Average, 2) } }
                        "Availability" { if ($latest.Average) { $availability = [math]::Round($latest.Average, 2) } }
                    }
                }
                Write-Host " Done" -ForegroundColor Green
            } catch { 
                Write-Host " Not Available" -ForegroundColor Yellow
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
            $utilization = if ($allocGB -gt 0 -and $usedGB -gt 0) { [math]::Round(($usedGB / $allocGB) * 100, 2) } else { 0 }

            # --- Save Row ---
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$sku,$($acc.Kind),$($acc.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$utilization,$transactions,$e2eLatency,$serverLatency,$availability,$status" |
                Out-File $tempFile -Append -Encoding UTF8

            # --- Backup Progress ---
            Copy-Item $tempFile $reportFile -Force

            # === WRITE CHECKPOINT ===
            Add-Content -Path $checkpoint -Value $key
            $CompletedList += $key
            $totalProcessed++

            Write-Host "   ✅ Completed: $($acc.StorageAccountName)" -ForegroundColor Green
            Write-Host "      Used: $usedGB GB / Allocated: $allocGB GB ($utilization%)" -ForegroundColor Cyan

        }
        catch {
            $errorMsg = $_.ToString()
            Write-Host "   ❌ Error: $errorMsg" -ForegroundColor Red
            Add-Content $logFile "$(Get-Date) [ERROR] Failed on $($acc.StorageAccountName): $errorMsg"
            
            # Save error row
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            "$timestamp,$($sub.Name),$($acc.ResourceGroupName),$($acc.StorageAccountName),$($acc.Location),$($acc.Sku.Name),$($acc.Kind),$($acc.AccessTier),,,,,,,,,,,,,,,,ERROR" |
                Out-File $tempFile -Append -Encoding UTF8
            Copy-Item $tempFile $reportFile -Force
            
            # Ask if user wants to skip this account after error (only if not in continue-without-prompt mode)
            if (-not $skipAllMode -and -not $continueWithoutPrompt) {
                Write-Host "`n❌ Error occurred. Options:" -ForegroundColor Red
                Write-Host "  [1] Continue (will retry on next run)" -ForegroundColor Green
                Write-Host "  [2] Skip this account" -ForegroundColor Yellow
                Write-Host "  [3] Skip all future accounts" -ForegroundColor Magenta
                Write-Host "  [4] Continue without prompting" -ForegroundColor Cyan
                Write-Host "  [5] Quit script" -ForegroundColor Red
                
                $errorChoice = Read-Host "Enter choice (1-5)"
                
                if ($errorChoice -eq "2") {
                    Add-Content -Path $skipFile -Value $key
                    $totalSkipped++
                    Write-Host "   ⏭️  Skipping this account" -ForegroundColor Yellow
                    continue AccountLoop
                }
                elseif ($errorChoice -eq "3") {
                    $skipAllMode = $true
                    Write-Host "   ⏭️  Auto-skip mode enabled" -ForegroundColor Magenta
                }
                elseif ($errorChoice -eq "4") {
                    $continueWithoutPrompt = $true
                    Write-Host "   🔄 Continue without prompting enabled" -ForegroundColor Cyan
                }
                elseif ($errorChoice -eq "5") {
                    Write-Host "`n🛑 Script stopped by user." -ForegroundColor Red
                    break MainLoop
                }
            }
        }
        
        # Show progress summary
        Write-Host "`n📊 Progress: $totalProcessed processed, $totalSkipped skipped" -ForegroundColor Cyan
    }
}

Write-Host "`n" + "=" * 60 -ForegroundColor Green
Write-Host "✅ STORAGE REPORT COMPLETED SUCCESSFULLY!" -ForegroundColor Green
Write-Host "=" * 60 -ForegroundColor Green
Write-Host "📁 Report: $reportFile" -ForegroundColor Cyan
Write-Host "🪵 Log: $logFile" -ForegroundColor Cyan
Write-Host "⏩ Resume checkpoint: $checkpoint" -ForegroundColor Cyan
Write-Host "⏭️  Skipped accounts: $skipFile" -ForegroundColor Cyan
Write-Host "📊 Summary: $totalProcessed processed, $totalSkipped skipped" -ForegroundColor Yellow

# Show skipped accounts if any
if ($totalSkipped -gt 0) {
    Write-Host "`n⏭️  Skipped Accounts:" -ForegroundColor Yellow
    Get-Content $skipFile | ForEach-Object {
        $parts = $_ -split '\|'
        Write-Host "   - $($parts[2])" -ForegroundColor Gray
    }
}