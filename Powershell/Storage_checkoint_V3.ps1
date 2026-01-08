<#
Azure Storage Full Inventory & 3-Month Growth Report - Production Script
Features:
  - Non-interactive login (device auth)
  - Scans ALL subscriptions automatically
  - Resume / checkpoint file (no duplicates)
  - Parallel processing (PowerShell 7+)
  - Retry with exponential backoff
  - CSV, JSON, XLSX outputs
  - HTML dashboard + console progress
  - Optional email summary (SMTP)
  - Thread-safe writes using named Mutex for parallel runs
Sample uploaded file path (for your reference):
  file:///mnt/data/83541296-2aff-4822-a5c4-0e9c61ce1d5f.png
#>

# REQUIRE PowerShell 7+
if ($PSVersionTable.PSEdition -ne 'Core') {
    Write-Warning "PowerShell 7+ (Core) is recommended for parallel execution. Continuing anyway..."
}

# -----------------------------
# CONFIGURATION — edit these
# -----------------------------
$Config = [PSCustomObject]@{
    ReportDir           = "$env:USERPROFILE\Desktop\AzureStorageReport"
    CsvTemp             = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AzureStorage_temp.csv"
    CsvFinal            = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AzureStorage_Final.csv"
    JsonFile            = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AzureStorageReport.json"
    ExcelFile           = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AzureStorageReport.xlsx"
    CheckpointFile      = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\checkpoint.txt"           # stores keys: subscriptionId|rg|storageAccount
    LogFile             = "run.log"
    DashboardHtml       = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\dashboard.html"

    ParallelDegree      = 6                          # PowerShell 7 - adjust to environment
    RetryCount          = 3
    RetryBaseSeconds    = 5
    GrowthThresholdGB   = 300

    # Email (optional) - leave SMTPHost empty to skip email
    SMTPHost            = ""                         # e.g. smtp.office365.com
    SMTPPort            = 587
    SMTPUseSSL          = $true
    SMTPUser            = ""                         # if required
    SMTPPassword        = ""                         # plaintext (or leave blank and script will skip auth)
    MailFrom            = "reports@example.com"
    MailTo              = "you@example.com"
    MailSubject         = "Azure Storage Report - Summary"

    # Metric time window settings
    MetricLookbackDays  = 1
    MetricTimeGrain     = (New-TimeSpan -Minutes 5)
}

# -----------------------------
# Prepare directories and files
# -----------------------------
$Config.ReportDir = (Resolve-Path -Path $Config.ReportDir -ErrorAction SilentlyContinue).Path
if (-not $Config.ReportDir) {
    New-Item -ItemType Directory -Path $Config.ReportDir -Force | Out-Null
    $Config.ReportDir = (Resolve-Path $Config.ReportDir).Path
}

$CsvTempPath   = Join-Path $Config.ReportDir $Config.CsvTemp
$CsvFinalPath  = Join-Path $Config.ReportDir $Config.CsvFinal
$JsonPath      = Join-Path $Config.ReportDir $Config.JsonFile
$ExcelPath     = Join-Path $Config.ReportDir $Config.ExcelFile
$Checkpoint    = Join-Path $Config.ReportDir $Config.CheckpointFile
$LogPath       = Join-Path $Config.ReportDir $Config.LogFile
$DashboardPath = Join-Path $Config.ReportDir $Config.DashboardHtml

# Ensure files exist
if (-not (Test-Path $CsvTempPath)) {
    "Timestamp,Subscription,SubscriptionId,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent,Growth3MonthGB,Flagged" |
        Out-File -FilePath $CsvTempPath -Encoding UTF8
}
if (-not (Test-Path $Checkpoint)) { New-Item -ItemType File -Path $Checkpoint | Out-Null }
if (-not (Test-Path $LogPath)) { New-Item -ItemType File -Path $LogPath | Out-Null }

# Mutex name for safe file appends across runspaces/processes
$mutexName = "Global\AzureStorageReport_Mutex"

# -----------------------------
# Logging helpers
# -----------------------------
function Log-Info($msg){ $line = "$(Get-Date -Format o) [INFO] $msg"; Add-Content -Path $LogPath -Value $line; Write-Host $msg -ForegroundColor Green }
function Log-Warn($msg){ $line = "$(Get-Date -Format o) [WARN] $msg"; Add-Content -Path $LogPath -Value $line; Write-Warning $msg }
function Log-Error($msg){ $line = "$(Get-Date -Format o) [ERROR] $msg"; Add-Content -Path $LogPath -Value $line; Write-Error $msg }

# -----------------------------
# Retry wrapper
# -----------------------------
function Invoke-WithRetry {
    param(
        [Parameter(Mandatory)][ScriptBlock]$Script,
        [int]$Retries = $Config.RetryCount,
        [int]$BaseSeconds = $Config.RetryBaseSeconds
    )
    $attempt = 0
    while ($true) {
        try {
            return & $Script
        } catch {
            $attempt++
            if ($attempt -ge $Retries) { throw $_ }
            $sleep = [math]::Pow(2, $attempt) * $BaseSeconds
            Log-Warn "Transient error: $($_.Exception.Message). Retrying in $sleep seconds (attempt $attempt/$Retries)..."
            Start-Sleep -Seconds $sleep
        }
    }
}

# -----------------------------
# Azure login (non-interactive selection; device auth)
# -----------------------------
Log-Info "Connecting to Azure (device auth)..."
Connect-AzAccount -UseDeviceAuthentication -ErrorAction Stop | Out-Null
Disable-AzContextAutosave -Scope Process | Out-Null

# build worklist
$worklist = @()
$subs = Get-AzSubscription -ErrorAction Stop
foreach ($s in $subs) {
    Log-Info "Enumerating subscription: $($s.Name)"
    Set-AzContext -SubscriptionId $s.Id -Force | Out-Null
    $sas = Get-AzStorageAccount -ErrorAction SilentlyContinue
    foreach ($sa in $sas) {
        $worklist += [PSCustomObject]@{
            SubscriptionName = $s.Name
            SubscriptionId   = $s.Id
            ResourceGroup    = $sa.ResourceGroupName
            StorageAccount   = $sa.StorageAccountName
            StorageId        = $sa.Id
            Location         = $sa.Location
            Sku              = $sa.Sku.Name
            Kind             = $sa.Kind
            AccessTier       = $sa.AccessTier
        }
    }
}
Log-Info "Total storage accounts discovered: $($worklist.Count)"

# load checkpoint set
$completed = [System.Collections.Generic.HashSet[string]]::new()
Get-Content $Checkpoint | ForEach-Object { if (-not [string]::IsNullOrWhiteSpace($_)) { $completed.Add($_) | Out-Null } }
Log-Info "Checkpoint items loaded: $($completed.Count)"

# -----------------------------
# Worker script (run in parallel)
# -----------------------------
$worker = {
    param($item, $config, $csvPath, $checkpointPath, $mutexName, $completedFile)

    # local helper to log to file (worker)
    function wLog($m){ Add-Content -Path $using:config.ReportDir\run_worker.log -Value "$(Get-Date -Format o) [WORKER] $m" }

    # compute key
    $key = "$($item.SubscriptionId)|$($item.ResourceGroup)|$($item.StorageAccount)"

    # skip if checkpoint says so
    if (Test-Path $checkpointPath) {
        $isDone = Select-String -Path $checkpointPath -Pattern "^$([regex]::Escape($key))$" -Quiet
        if ($isDone) { wLog "Skipping $key (already completed)"; return $null }
    }

    # Acquire mutex (named) for safe file appends
    $mutex = New-Object System.Threading.Mutex($false, $mutexName)

    try {
        # Wrap heavy calls in retry wrapper
        $res = Invoke-WithRetry -Script {
            # Get storage context
            $saObj = Get-AzStorageAccount -ResourceGroupName $item.ResourceGroup -Name $item.StorageAccount -ErrorAction Stop
            $ctx = $saObj.Context

            # Counts (some calls may be slow or restricted)
            $containerCount = 0; $blobCount = 0; $fileShareCount = 0; $tableCount = 0; $queueCount = 0
            try { $containers = Get-AzStorageContainer -Context $ctx -ErrorAction Stop; $containerCount = $containers.Count } catch {}
            try { foreach ($c in $containers) { $b = Get-AzStorageBlob -Container $c.Name -Context $ctx -ErrorAction SilentlyContinue; $blobCount += ($b.Count) } } catch {}
            try { $fileShareCount = (Get-AzStorageShare -Context $ctx -ErrorAction SilentlyContinue).Count } catch {}
            try { $tableCount = (Get-AzStorageTable -Context $ctx -ErrorAction SilentlyContinue).Count } catch {}
            try { $queueCount = (Get-AzStorageQueue -Context $ctx -ErrorAction SilentlyContinue).Count } catch {}

            # Metrics: account-level
            $usedGB = 0; $allocGB = 0; $transactions = 0
            try {
                $metricNames = @("UsedCapacity","Transactions")
                $metrics = Get-AzMetric -ResourceId $item.StorageId -MetricName $metricNames -MetricNamespace "Microsoft.Storage/storageAccounts" -TimeGrain $using:config.MetricTimeGrain -StartTime (Get-Date).AddDays(-$using:config.MetricLookbackDays) -EndTime (Get-Date) -ErrorAction Stop
                foreach ($m in $metrics) {
                    $latest = $m.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1
                    switch ($m.Name.Value) {
                        "UsedCapacity" { if ($latest.Average) { $usedGB = [math]::Round($latest.Average/1GB,2) } elseif ($latest.Total) { $usedGB = [math]::Round($latest.Total/1GB,2) } }
                        "Transactions" { $transactions = [math]::Round($latest.Total,0) }
                    }
                }
            } catch {}

            # Blob service metrics
            $e2eLatency=0; $serverLatency=0; $availability=0
            try {
                $blobRes = "$($item.StorageId)/blobServices/default"
                $blobMetrics = Get-AzMetric -ResourceId $blobRes -MetricName @("SuccessE2ELatency","SuccessServerLatency","Availability") -MetricNamespace "Microsoft.Storage/storageAccounts" -TimeGrain $using:config.MetricTimeGrain -StartTime (Get-Date).AddDays(-$using:config.MetricLookbackDays) -EndTime (Get-Date) -ErrorAction Stop
                foreach ($m in $blobMetrics) {
                    $latest = $m.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1
                    switch ($m.Name.Value) {
                        "SuccessE2ELatency" { $e2eLatency = [math]::Round($latest.Average,2) }
                        "SuccessServerLatency" { $serverLatency = [math]::Round($latest.Average,2) }
                        "Availability" { $availability = [math]::Round($latest.Average,2) }
                    }
                }
            } catch {}

            # Allocated capacity: attempt to fetch ProvisionedCapacity metric, fallback to SKU heuristic
            try {
                $allocMetric = Get-AzMetric -ResourceId $item.StorageId -MetricName "ProvisionedCapacity" -MetricNamespace "Microsoft.Storage/storageAccounts" -StartTime (Get-Date).AddDays(-1) -EndTime (Get-Date) -TimeGrain (New-TimeSpan -Minutes 5) -ErrorAction Stop
                if ($allocMetric.Data.Count -gt 0) {
                    $allocGB = [math]::Round((($allocMetric.Data | Sort-Object TimeStamp -Descending | Select-Object -First 1).Average)/1GB,2)
                }
            } catch {}
            if ($allocGB -eq 0) {
                switch -Wildcard ($item.Sku) { "*Standard*" { $allocGB=5120 } "*Premium*" { $allocGB=1024 } default { $allocGB=5120 } }
            }

            # 3-month growth: compare used capacity now vs 3 months ago (one-day sample)
            $growth3 = 0
            try {
                $past = Get-AzMetric -ResourceId $item.StorageId -MetricName "UsedCapacity" -MetricNamespace "Microsoft.Storage/storageAccounts" -StartTime (Get-Date).AddMonths(-3) -EndTime (Get-Date).AddMonths(-3).AddDays(1) -TimeGrain (New-TimeSpan -Days 1) -ErrorAction Stop
                if ($past.Data.Count -gt 0) {
                    $pastUsed = ($past.Data | Select-Object -First 1).Average
                    $pastGB = [math]::Round($pastUsed/1GB,2)
                    $growth3 = [math]::Round($usedGB - $pastGB,2)
                }
            } catch {}

            $util = if ($allocGB -gt 0) { [math]::Round(($usedGB/$allocGB)*100,2) } else { 0 }

            # Build CSV row
            $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
            $flagged = if ($growth3 -ge $using:config.GrowthThresholdGB) { "Yes" } else { "No" }

            $row = "$timestamp,$($item.SubscriptionName),$($item.SubscriptionId),$($item.ResourceGroup),$($item.StorageAccount),$($item.Location),$($item.Sku),$($item.Kind),$($item.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$util,$transactions,$e2eLatency,$serverLatency,$availability,$growth3,$flagged"

            # Acquire mutex before writing to CSV & checkpoint
            $mutex.WaitOne()
            try {
                # Append to CSV
                $row | Out-File -FilePath $csvPath -Append -Encoding UTF8

                # Append to checkpoint (single line key)
                $key = "$($item.SubscriptionId)|$($item.ResourceGroup)|$($item.StorageAccount)"
                Add-Content -Path $checkpointPath -Value $key
            } finally {
                $mutex.ReleaseMutex()
            }

            # return summary object
            return [PSCustomObject]@{
                Subscription = $item.SubscriptionName
                StorageAccount = $item.StorageAccount
                Growth3MonthGB = $growth3
                UsedGB = $usedGB
            }
        } -Retries $using:config.RetryCount -BaseSeconds $using:config.RetryBaseSeconds
    } catch {
        wLog "Failed item $($item.StorageAccount): $($_.Exception.Message)"
        return $null
    } finally {
        if ($mutex) { $mutex.Dispose() }
    }
}

# -----------------------------
# Execute (parallel or sequential)
# -----------------------------
$results = @()
if ($Config.ParallelDegree -gt 1 -and $PSVersionTable.PSEdition -eq 'Core') {
    Log-Info "Running in parallel with throttle $($Config.ParallelDegree)"
    $results = $worklist | ForEach-Object -Parallel {
        param($item,$workerScript,$config,$csv,$checkpoint,$mutexName)
        # Import Az inside runspace to ensure modules are available
        Import-Module Az -ErrorAction SilentlyContinue
        & $workerScript -item $item -config $config -csvPath $csv -checkpointPath $checkpoint -mutexName $mutexName -completedFile $checkpoint
    } -ThrottleLimit $Config.ParallelDegree -ArgumentList ($worker, $Config, $CsvTempPath, $Checkpoint, $mutexName)
} else {
    Log-Info "Running sequentially"
    foreach ($item in $worklist) {
        $r = & $worker -item $item -config $Config -csvPath $CsvTempPath -checkpointPath $Checkpoint -mutexName $mutexName -completedFile $Checkpoint
        if ($r) { $results += $r }
    }
}

# -----------------------------
# Finalize outputs: CSV -> Excel, JSON, Dashboard
# -----------------------------
# Copy temp to final (atomic)
Copy-Item -Path $CsvTempPath -Destination $CsvFinalPath -Force

# Export to JSON
Import-Csv $CsvFinalPath | ConvertTo-Json -Depth 4 | Out-File -FilePath $JsonPath -Encoding UTF8

# Convert to Excel if ImportExcel available
if (Get-Module -ListAvailable -Name ImportExcel) {
    Import-Csv $CsvFinalPath | Export-Excel -Path $ExcelPath -AutoSize -WorksheetName "StorageReport" -BoldTopRow
    Log-Info "Excel exported: $ExcelPath"
} else {
    Log-Warn "ImportExcel module not available. Skipping Excel export."
}

# Dashboard (simple HTML)
$total = $worklist.Count
$flagged = $results | Where-Object { $_.Growth3MonthGB -ge $Config.GrowthThresholdGB }
$html = "<html><body><h2>Azure Storage Report</h2><p>Run Time: $(Get-Date)</p><p>Total Accounts: $total</p><p>Flagged (> $($Config.GrowthThresholdGB) GB): $($flagged.Count)</p><table border='1'><tr><th>Subscription</th><th>Account</th><th>Growth3MonthGB</th><th>UsedGB</th></tr>"
foreach ($f in $flagged) { $html += "<tr><td>$($f.Subscription)</td><td>$($f.StorageAccount)</td><td>$($f.Growth3MonthGB)</td><td>$($f.UsedGB)</td></tr>" }
$html += "</table></body></html>"
$html | Out-File -FilePath $DashboardPath -Encoding UTF8

Log-Info "CSV: $CsvFinalPath"
Log-Info "JSON: $JsonPath"
if (Test-Path $ExcelPath) { Log-Info "Excel: $ExcelPath" }
Log-Info "Dashboard: $DashboardPath"
Log-Info "Log: $LogPath"
Log-Info "Checkpoint: $Checkpoint"

# -----------------------------
# Optional: send email with dashboard and attachment
# -----------------------------
if ($Config.SMTPHost -ne "") {
    Log-Info "Sending email summary..."
    try {
        $body = Get-Content $DashboardPath -Raw
        $securePwd = if ($Config.SMTPPassword) { ConvertTo-SecureString $Config.SMTPPassword -AsPlainText -Force } else { $null }
        $cred = if ($securePwd) { New-Object System.Management.Automation.PSCredential($Config.SMTPUser, $securePwd) } else { $null }

        Send-MailMessage -SmtpServer $Config.SMTPHost -Port $Config.SMTPPort -UseSsl:$Config.SMTPUseSSL `
            -From $Config.MailFrom -To $Config.MailTo -Subject $Config.MailSubject -BodyAsHtml -Body $body `
            -Credential $cred -Attachments $CsvFinalPath -ErrorAction Stop

        Log-Info "Email sent to $($Config.MailTo)"
    } catch {
        Log-Warn "Failed to send email: $($_.Exception.Message)"
    }
} else {
    Log-Info "Email skipped (SMTPHost not configured)"
}

Log-Info "All done."
