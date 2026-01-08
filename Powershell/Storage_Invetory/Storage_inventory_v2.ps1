<#
===================================================================================
 Azure Storage Full Utilization + Performance Report (Enhanced)
-----------------------------------------------------------------------------------
 - Iterates all subscriptions with resume support
 - Accurate counts: Containers, Blobs, File Shares, Tables, Queues
 - Real storage capacity metrics (not estimated)
 - Comprehensive performance metrics with proper time ranges
 - Detailed error handling and logging
 - Progress tracking and resume capability
===================================================================================
#>

$ErrorActionPreference = "Continue"
$ProgressPreference = "SilentlyContinue"

# ==== Enhanced Configuration ====
$reportDir  = "C:\StorageReports"
$reportFile = "$reportDir\AzureStorageDetailedReport.csv"
$tempFile   = "$reportDir\AzureStorageDetailedReport_temp.csv"
$logFile    = "$reportDir\StorageReport.log"
$checkpoint = "$reportDir\StorageReport_checkpoint.json"
$summaryFile = "$reportDir\StorageReport_Summary.txt"

# ==== Ensure output directory ====
if (!(Test-Path $reportDir)) { 
    New-Item -ItemType Directory -Path $reportDir -Force | Out-Null
    Write-Host "📁 Created report directory: $reportDir" -ForegroundColor Green
}

# ==== Enhanced Logging Function ====
function Write-EnhancedLog {
    param([string]$Message, [string]$Type = "INFO")
    
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $logEntry = "[$timestamp] [$Type] $Message"
    
    # Console output with colors
    switch ($Type) {
        "ERROR" { Write-Host $logEntry -ForegroundColor Red }
        "WARNING" { Write-Host $logEntry -ForegroundColor Yellow }
        "SUCCESS" { Write-Host $logEntry -ForegroundColor Green }
        "INFO" { Write-Host $logEntry -ForegroundColor Cyan }
        default { Write-Host $logEntry -ForegroundColor White }
    }
    
    # File logging
    Add-Content -Path $logFile -Value $logEntry
}

# ==== Initialize Enhanced CSV with Headers ====
if (!(Test-Path $tempFile)) {
    $headers = @(
        "Timestamp",
        "SubscriptionName",
        "SubscriptionId", 
        "ResourceGroup",
        "StorageAccountName",
        "Location",
        "SKU",
        "Kind",
        "AccessTier",
        "ProvisioningState",
        "PrimaryLocation",
        "SecondaryLocation",
        "ContainerCount",
        "BlobCount", 
        "FileShareCount",
        "TableCount",
        "QueueCount",
        "UsedCapacityGB",
        "AvailableGB",
        "UtilizationPercent",
        "TotalIngressGB",
        "TotalEgressGB",
        "TransactionCount",
        "SuccessE2ELatencyMs",
        "SuccessServerLatencyMs", 
        "AvailabilityPercent",
        "BlobCapacityGB",
        "FileShareCapacityGB",
        "TableCapacityGB",
        "QueueCapacityGB",
        "LastModified",
        "ErrorDetails"
    ) -join ","
    
    $headers | Out-File $tempFile -Encoding UTF8
    Write-EnhancedLog "Initialized CSV template" -Type "SUCCESS"
}

# ==== Enhanced Checkpoint Management ====
$CompletedAccounts = @{}
if (Test-Path $checkpoint) {
    try {
        $checkpointData = Get-Content $checkpoint | ConvertFrom-Json
        $CompletedAccounts = @{}
        $checkpointData | ForEach-Object { $CompletedAccounts[$_] = $true }
        Write-EnhancedLog "Resuming from checkpoint: $($CompletedAccounts.Count) accounts already processed" -Type "INFO"
    }
    catch {
        Write-EnhancedLog "Checkpoint file corrupted, starting fresh" -Type "WARNING"
        $CompletedAccounts = @{}
    }
}

# ==== Azure Connection with Validation ====
try {
    Write-EnhancedLog "🔐 Connecting to Azure..." -Type "INFO"
    $context = Get-AzContext
    if (!$context -or !$context.Account) {
        Write-EnhancedLog "No active Azure session found. Requesting login..." -Type "WARNING"
        Connect-AzAccount -UseDeviceAuthentication
    }
    $context = Get-AzContext
    Write-EnhancedLog "Connected as: $($context.Account.Id)" -Type "SUCCESS"
}
catch {
    Write-EnhancedLog "Failed to connect to Azure: $($_.Exception.Message)" -Type "ERROR"
    exit 1
}

# ==== Get All Subscriptions ====
try {
    $subscriptions = Get-AzSubscription
    Write-EnhancedLog "Found $($subscriptions.Count) subscriptions" -Type "SUCCESS"
}
catch {
    Write-EnhancedLog "Failed to get subscriptions: $($_.Exception.Message)" -Type "ERROR"
    exit 1
}

# ==== Enhanced Storage Account Processing Function ====
function Get-StorageAccountDetails {
    param(
        [object]$StorageAccount,
        [object]$Subscription,
        [object]$Context
    )
    
    $accountDetails = @{
        Timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        SubscriptionName = $Subscription.Name
        SubscriptionId = $Subscription.Id
        ResourceGroup = $StorageAccount.ResourceGroupName
        StorageAccountName = $StorageAccount.StorageAccountName
        Location = $StorageAccount.Location
        SKU = $StorageAccount.Sku.Name
        Kind = $StorageAccount.Kind
        AccessTier = if ($StorageAccount.AccessTier) { $StorageAccount.AccessTier } else { "N/A" }
        ProvisioningState = $StorageAccount.ProvisioningState
        PrimaryLocation = $StorageAccount.PrimaryLocation
        SecondaryLocation = if ($StorageAccount.SecondaryLocation) { $StorageAccount.SecondaryLocation } else { "N/A" }
        ErrorDetails = $null
    }
    
    try {
        $ctx = $StorageAccount.Context
        
        # === CONTAINERS & BLOBS ===
        Write-EnhancedLog "   Processing containers and blobs..." -Type "INFO"
        $containers = @(Get-AzStorageContainer -Context $ctx -ErrorAction SilentlyContinue)
        $accountDetails.ContainerCount = $containers.Count
        $accountDetails.BlobCount = 0
        $accountDetails.BlobCapacityGB = 0
        
        foreach ($container in $containers) {
            try {
                $blobs = @(Get-AzStorageBlob -Container $container.Name -Context $ctx -ErrorAction SilentlyContinue)
                $accountDetails.BlobCount += $blobs.Count
                $containerSize = ($blobs | Measure-Object -Property Length -Sum).Sum
                $accountDetails.BlobCapacityGB += [math]::Round($containerSize / 1GB, 2)
            }
            catch {
                Write-EnhancedLog "     Failed to process container $($container.Name): $($_.Exception.Message)" -Type "WARNING"
            }
        }
        
        # === FILE SHARES ===
        Write-EnhancedLog "   Processing file shares..." -Type "INFO"
        $fileShares = @(Get-AzStorageShare -Context $ctx -ErrorAction SilentlyContinue)
        $accountDetails.FileShareCount = $fileShares.Count
        $accountDetails.FileShareCapacityGB = 0
        
        foreach ($share in $fileShares) {
            try {
                $shareStats = $share.Properties
                if ($shareStats.Quota -gt 0) {
                    $usedSpace = $shareStats.Quota - $shareStats.RemainingQuota
                    $accountDetails.FileShareCapacityGB += [math]::Round($usedSpace / 1GB, 2)
                }
            }
            catch {
                # Continue if share stats are unavailable
            }
        }
        
        # === TABLES ===
        Write-EnhancedLog "   Processing tables..." -Type "INFO"
        $tables = @(Get-AzStorageTable -Context $ctx -ErrorAction SilentlyContinue)
        $accountDetails.TableCount = $tables.Count
        $accountDetails.TableCapacityGB = 0  # Tables size requires additional API calls
        
        # === QUEUES ===
        Write-EnhancedLog "   Processing queues..." -Type "INFO"
        $queues = @(Get-AzStorageQueue -Context $ctx -ErrorAction SilentlyContinue)
        $accountDetails.QueueCount = $queues.Count
        $accountDetails.QueueCapacityGB = 0  # Queue size requires message enumeration
        
        # === PERFORMANCE METRICS (Last 7 days for better accuracy) ===
        Write-EnhancedLog "   Fetching performance metrics..." -Type "INFO"
        $endTime = Get-Date
        $startTime = $endTime.AddDays(-7)
        
        $metricConfig = @(
            @{Name = "UsedCapacity"; Statistic = "Average" },
            @{Name = "Transactions"; Statistic = "Total" },
            @{Name = "SuccessE2ELatency"; Statistic = "Average" },
            @{Name = "SuccessServerLatency"; Statistic = "Average" },
            @{Name = "Availability"; Statistic = "Average" },
            @{Name = "Ingress"; Statistic = "Total" },
            @{Name = "Egress"; Statistic = "Total" }
        )
        
        foreach ($metric in $metricConfig) {
            try {
                $metricData = Get-AzMetric -ResourceId $StorageAccount.Id -MetricName $metric.Name -StartTime $startTime -EndTime $endTime -TimeGrain 1:00:00 -WarningAction SilentlyContinue
                
                if ($metricData.Data.Count -gt 0) {
                    switch ($metric.Name) {
                        "UsedCapacity" { 
                            $latest = $metricData.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1
                            $accountDetails.UsedCapacityGB = [math]::Round($latest.Average / 1GB, 2)
                        }
                        "Transactions" { 
                            $accountDetails.TransactionCount = [math]::Round(($metricData.Data | Measure-Object -Property Total -Sum).Sum, 0)
                        }
                        "SuccessE2ELatency" { 
                            $accountDetails.SuccessE2ELatencyMs = [math]::Round(($metricData.Data | Measure-Object -Property Average -Average).Average, 2)
                        }
                        "SuccessServerLatency" { 
                            $accountDetails.SuccessServerLatencyMs = [math]::Round(($metricData.Data | Measure-Object -Property Average -Average).Average, 2)
                        }
                        "Availability" { 
                            $accountDetails.AvailabilityPercent = [math]::Round(($metricData.Data | Measure-Object -Property Average -Average).Average, 2)
                        }
                        "Ingress" { 
                            $accountDetails.TotalIngressGB = [math]::Round(($metricData.Data | Measure-Object -Property Total -Sum).Sum / 1GB, 2)
                        }
                        "Egress" { 
                            $accountDetails.TotalEgressGB = [math]::Round(($metricData.Data | Measure-Object -Property Total -Sum).Sum / 1GB, 2)
                        }
                    }
                }
            }
            catch {
                Write-EnhancedLog "     Metric $($metric.Name) failed: $($_.Exception.Message)" -Type "WARNING"
            }
        }
        
        # === CALCULATE UTILIZATION ===
        $accountDetails.AvailableGB = 5120  # Standard default
        if ($StorageAccount.Sku.Name -like "*Premium*") { $accountDetails.AvailableGB = 1024 }
        if ($StorageAccount.Sku.Name -like "*LRS*" -and $StorageAccount.Kind -eq "FileStorage") { $accountDetails.AvailableGB = 102400 } # 100TB for premium files
        
        if ($accountDetails.UsedCapacityGB -gt 0 -and $accountDetails.AvailableGB -gt 0) {
            $accountDetails.UtilizationPercent = [math]::Round(($accountDetails.UsedCapacityGB / $accountDetails.AvailableGB) * 100, 2)
        } else {
            $accountDetails.UtilizationPercent = 0
        }
        
        $accountDetails.LastModified = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        
    }
    catch {
        $accountDetails.ErrorDetails = $_.Exception.Message
        Write-EnhancedLog "   Failed to process storage account: $($_.Exception.Message)" -Type "ERROR"
    }
    
    return $accountDetails
}

# ==== MAIN PROCESSING LOOP ====
$totalAccounts = 0
$processedAccounts = 0
$failedAccounts = 0

foreach ($sub in $subscriptions) {
    Write-EnhancedLog "`n📦 Processing Subscription: $($sub.Name)" -Type "INFO"
    
    try {
        Set-AzContext -SubscriptionId $sub.Id | Out-Null
        
        $accounts = Get-AzStorageAccount
        Write-EnhancedLog "   Found $($accounts.Count) storage accounts" -Type "INFO"
        $totalAccounts += $accounts.Count
        
        foreach ($acc in $accounts) {
            $accountKey = "$($sub.Id)|$($acc.ResourceGroupName)|$($acc.StorageAccountName)"
            
            # Skip if already processed
            if ($CompletedAccounts.ContainsKey($accountKey)) {
                Write-EnhancedLog "   ✅ Skipping (processed): $($acc.StorageAccountName)" -Type "INFO"
                continue
            }
            
            try {
                Write-EnhancedLog "   🔄 Processing: $($acc.StorageAccountName)" -Type "INFO"
                
                $accountDetails = Get-StorageAccountDetails -StorageAccount $acc -Subscription $sub -Context $ctx
                
                # Create CSV row
                $csvRow = @(
                    $accountDetails.Timestamp,
                    $accountDetails.SubscriptionName,
                    $accountDetails.SubscriptionId,
                    $accountDetails.ResourceGroup,
                    $accountDetails.StorageAccountName,
                    $accountDetails.Location,
                    $accountDetails.SKU,
                    $accountDetails.Kind,
                    $accountDetails.AccessTier,
                    $accountDetails.ProvisioningState,
                    $accountDetails.PrimaryLocation,
                    $accountDetails.SecondaryLocation,
                    $accountDetails.ContainerCount,
                    $accountDetails.BlobCount,
                    $accountDetails.FileShareCount,
                    $accountDetails.TableCount,
                    $accountDetails.QueueCount,
                    $accountDetails.UsedCapacityGB,
                    $accountDetails.AvailableGB,
                    $accountDetails.UtilizationPercent,
                    $accountDetails.TotalIngressGB,
                    $accountDetails.TotalEgressGB,
                    $accountDetails.TransactionCount,
                    $accountDetails.SuccessE2ELatencyMs,
                    $accountDetails.SuccessServerLatencyMs,
                    $accountDetails.AvailabilityPercent,
                    $accountDetails.BlobCapacityGB,
                    $accountDetails.FileShareCapacityGB,
                    $accountDetails.TableCapacityGB,
                    $accountDetails.QueueCapacityGB,
                    $accountDetails.LastModified,
                    $accountDetails.ErrorDetails
                ) -join ","
                
                # Write to CSV
                $csvRow | Out-File $tempFile -Append -Encoding UTF8
                
                # Update checkpoint
                $CompletedAccounts[$accountKey] = $true
                $CompletedAccounts.Keys | ConvertTo-Json | Out-File $checkpoint -Encoding UTF8
                
                # Backup to final file
                Copy-Item $tempFile $reportFile -Force -ErrorAction SilentlyContinue
                
                $processedAccounts++
                Write-EnhancedLog "   ✅ Completed: $($acc.StorageAccountName)" -Type "SUCCESS"
                
                # Progress update
                $progress = [math]::Round(($processedAccounts / $totalAccounts) * 100, 2)
                Write-EnhancedLog "   📊 Overall Progress: $processedAccounts/$totalAccounts ($progress%)" -Type "INFO"
                
                # Small delay to avoid throttling
                Start-Sleep -Milliseconds 500
            }
            catch {
                $failedAccounts++
                Write-EnhancedLog "   ❌ Failed: $($acc.StorageAccountName) - $($_.Exception.Message)" -Type "ERROR"
                Add-Content $logFile "[ERROR] $accountKey - $($_.Exception.Message)"
            }
        }
    }
    catch {
        Write-EnhancedLog "   Failed to process subscription $($sub.Name): $($_.Exception.Message)" -Type "ERROR"
    }
}

# ==== GENERATE SUMMARY REPORT ====
try {
    if (Test-Path $reportFile) {
        $data = Import-Csv $reportFile
        $successCount = ($data | Where-Object { [string]::IsNullOrEmpty($_.ErrorDetails) }).Count
        
        $summary = @"
AZURE STORAGE DETAILED REPORT - SUMMARY
========================================
Generated: $(Get-Date)
Report Directory: $reportDir

PROCESSING SUMMARY:
-------------------
Total Subscriptions: $($subscriptions.Count)
Total Storage Accounts: $totalAccounts
Successfully Processed: $successCount
Failed Accounts: $failedAccounts
Completion Rate: $([math]::Round(($successCount / $totalAccounts) * 100, 2))%

OUTPUT FILES:
-------------
Main Report: $reportFile
Temporary File: $tempFile
Log File: $logFile
Checkpoint: $checkpoint
Summary: $summaryFile

CAPACITY SUMMARY:
-----------------
Total Used Capacity: $(($data | Where-Object { $_.UsedCapacityGB -ne '' } | Measure-Object -Property UsedCapacityGB -Sum).Sum) GB
Total Blob Count: $(($data | Measure-Object -Property BlobCount -Sum).Sum)
Total File Shares: $(($data | Measure-Object -Property FileShareCount -Sum).Sum)
Total Containers: $(($data | Measure-Object -Property ContainerCount -Sum).Sum)
Total Queues: $(($data | Measure-Object -Property QueueCount -Sum).Sum)
Total Tables: $(($data | Measure-Object -Property TableCount -Sum).Sum)

STORAGE ACCOUNT TYPES:
----------------------
$($data | Group-Object SKU | ForEach-Object { "  $($_.Name): $($_.Count) accounts" } | Out-String)

TOP 10 MOST UTILIZED ACCOUNTS:
------------------------------
$(($data | Sort-Object { [double]$_.UtilizationPercent } -Descending | Select-Object -First 10 | ForEach-Object { "  $($_.StorageAccountName): $($_.UtilizationPercent)% ($($_.UsedCapacityGB) GB / $($_.AvailableGB) GB)" }) -join "`n")
"@
        
        $summary | Out-File $summaryFile -Encoding UTF8
        Write-EnhancedLog "Summary report generated: $summaryFile" -Type "SUCCESS"
    }
}
catch {
    Write-EnhancedLog "Failed to generate summary: $($_.Exception.Message)" -Type "WARNING"
}

# ==== FINAL OUTPUT ====
Write-Host "`n" -NoNewline
Write-Host "=" * 60 -ForegroundColor Cyan
Write-Host "✅ STORAGE REPORT COMPLETED!" -ForegroundColor Green
Write-Host "=" * 60 -ForegroundColor Cyan
Write-Host "📊 Total Accounts Processed: $processedAccounts/$totalAccounts" -ForegroundColor White
Write-Host "❌ Failed Accounts: $failedAccounts" -ForegroundColor Red
Write-Host "📁 Main Report: $reportFile" -ForegroundColor Yellow
Write-Host "📋 Summary: $summaryFile" -ForegroundColor Yellow
Write-Host "🪵 Log File: $logFile" -ForegroundColor Yellow
Write-Host "⏩ Resume Checkpoint: $checkpoint" -ForegroundColor Cyan
Write-Host "=" * 60 -ForegroundColor Cyan