# Run in PowerShell 7+ (pwsh)
# Prereqs: az CLI logged in (az login), ImportExcel module installed for Excel export.

$ErrorActionPreference = "Stop"
$ReportDir = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Storage_Invetory"
if (-not (Test-Path $ReportDir)) { New-Item -Path $ReportDir -ItemType Directory | Out-Null }

$CsvTemp   = Join-Path $ReportDir "Storage_FAST_temp.csv"
$CsvFinal  = Join-Path $ReportDir "Storage_FAST_Report.csv"
$ExcelOut  = Join-Path $ReportDir "Storage_FAST_Report.xlsx"
$Checkpoint= Join-Path $ReportDir "Storage_FAST_checkpoint.txt"
$LogFile   = Join-Path $ReportDir "Storage_FAST_errors.log"

# CSV header
$header = "Timestamp,Subscription,SubscriptionId,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,AllocatedCapacityGB,UtilizationPercent,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent"
if (-not (Test-Path $CsvTemp)) { $header | Out-File -FilePath $CsvTemp -Encoding UTF8 }

# ensure checkpoint and log exist
if (-not (Test-Path $Checkpoint)) { New-Item -Path $Checkpoint -ItemType File | Out-Null }
if (-not (Test-Path $LogFile)) { New-Item -Path $LogFile -ItemType File | Out-Null }

# helper: read completed keys into a HashSet for quick lookup
$Completed = [System.Collections.Generic.HashSet[string]]::new()
Get-Content $Checkpoint | ForEach-Object { if (-not [string]::IsNullOrWhiteSpace($_)) { $Completed.Add($_) | Out-Null } }

# retry helper (for REST & CLI calls)
function Invoke-Retry {
    param(
        [ScriptBlock]$Action,
        [int]$Retries = 4,
        [int]$BaseSeconds = 4
    )
    $attempt = 0
    while ($true) {
        try {
            return & $Action
        } catch {
            $attempt++
            if ($attempt -ge $Retries) { throw $_ }
            $wait = [math]::Round(([math]::Pow(2,$attempt) * $BaseSeconds),0)
            Write-Host "Transient error: $($_.Exception.Message). Retrying in $wait s (attempt $attempt/$Retries)..." -ForegroundColor Yellow
            Start-Sleep -Seconds $wait
        }
    }
}

# helper: call az rest and return JSON object
function AzRestGet {
    param($uri)
    return Invoke-Retry -Action { az rest --method GET --uri $uri --output json | ConvertFrom-Json }
}

# helper: call POST (for listKeys)
function AzRestPost {
    param($uri, $body = $null)
    return Invoke-Retry -Action { az rest --method POST --uri $uri --body ($body | ConvertTo-Json -Depth 10) --output json | ConvertFrom-Json }
}

# -------------------------------------------------------------------------
# Discover storage accounts fast using Resource Graph (cross-subscription)
# -------------------------------------------------------------------------
Write-Host "Discovering storage accounts via Resource Graph..." -ForegroundColor Cyan
# get subscriptions available
$subs = az account list --output json | ConvertFrom-Json

$storageList = @()
foreach ($s in $subs) {
    Write-Host "Enumerating subscription: $($s.name)" -ForegroundColor Cyan
    $subId = $s.id

    # Resource Graph query to get storage accounts in this subscription
    $rgQuery = @"
Resources
| where type =~ 'microsoft.storage/storageaccounts'
| where subscriptionId =~ '$subId'
| project id, name, resourceGroup, location, sku = tostring(sku.name), kind = tostring(kind), accessTier = tostring(properties.accessTier)
"@
    # use az rest for Resource Graph - the endpoint:
    $rgUri = "https://management.azure.com/providers/Microsoft.ResourceGraph/resources?api-version=2019-04-01"
    $rgBody = @{ query = $rgQuery }
    try {
        $rgResp = Invoke-Retry -Action { az rest --method POST --uri $rgUri --body ($rgBody | ConvertTo-Json -Depth 10) --headers @{"Content-Type"="application/json"} --output json | ConvertFrom-Json }
        if ($rgResp.data.value) {
            foreach ($r in $rgResp.data.value) {
                $storageList += [PSCustomObject]@{
                    SubscriptionName = $s.name
                    SubscriptionId   = $s.id
                    Id               = $r.id
                    Name             = $r.name
                    ResourceGroup    = $r.resourceGroup
                    Location         = $r.location
                    SKU              = $r.sku
                    Kind             = $r.kind
                    AccessTier       = $r.accessTier
                }
            }
        }
    } catch {
        Add-Content -Path $LogFile -Value "$(Get-Date -Format o) [ERROR] Resource Graph failed for $($s.name): $($_.Exception.Message)"
        continue
    }
}

Write-Host "Total storage accounts discovered: $($storageList.Count)" -ForegroundColor Green
if ($storageList.Count -eq 0) { Write-Host "No storage accounts found. Exiting." ; exit 0 }

# -------------------------------------------------------------------------
# Worker function — processes a single storage account (uses management & data plane)
# -------------------------------------------------------------------------
function Process-StorageAccount {
    param($item)  # PSCustomObject with SubscriptionId, Name, ResourceGroup, Id, SKU, Kind, AccessTier

    $key = "$($item.SubscriptionId)|$($item.ResourceGroup)|$($item.Name)"
    if ($Completed.Contains($key)) { return $null }

    try {
        # switch subscription context for management calls
        # (az rest accepts full resourceId, but some CLI data-plane commands need account key)
        $subId = $item.SubscriptionId
        # get storage account keys (management plane POST)
        $listKeysUri = "https://management.azure.com$($item.Id)/listKeys?api-version=2021-04-01"
        $keysObj = AzRestPost -uri $listKeysUri
        if (-not $keysObj.keys -or $keysObj.keys.Count -eq 0) {
            throw "Failed to obtain keys for $($item.Name)"
        }
        # take first key
        $acctKey = $keysObj.keys[0].value

        # -------------------------
        # Containers list (data-plane via az storage)
        # -------------------------
        $containersJson = Invoke-Retry -Action { az storage container list --account-name $item.Name --account-key $acctKey --output json } 
        $containers = $null
        try { $containers = $containersJson | ConvertFrom-Json } catch { $containers = @() }
        $containerCount = ($containers | Measure-Object).Count

        # Count blobs by iterating containers but do it efficiently
        $blobCount = 0
        foreach ($c in $containers) {
            # list blobs with --num-results to page; we will count via Azure CLI which returns array
            $blobsJson = Invoke-Retry -Action { az storage blob list --container-name $c.name --account-name $item.Name --account-key $acctKey --output json } 
            try {
                $blobs = $blobsJson | ConvertFrom-Json
                $blobCount += ($blobs | Measure-Object).Count
            } catch {
                # if parsing fails, continue
            }
        }

        # -------------------------
        # FileShares / Tables / Queues - management plane (list)
        # -------------------------
        $fsUri = "https://management.azure.com$($item.Id)/fileServices/default/shares?api-version=2023-01-01"
        $fsObj = AzRestGet -uri $fsUri
        $fileShareCount = if ($fsObj -and $fsObj.value) { $fsObj.value.Count } else { 0 }

        $tablesUri = "https://management.azure.com$($item.Id)/tableServices/default/tables?api-version=2023-01-01"
        $tablesObj = AzRestGet -uri $tablesUri
        $tableCount = if ($tablesObj -and $tablesObj.value) { $tablesObj.value.Count } else { 0 }

        $queuesUri = "https://management.azure.com$($item.Id)/queueServices/default/queues?api-version=2023-01-01"
        $queuesObj = AzRestGet -uri $queuesUri
        $queueCount = if ($queuesObj -and $queuesObj.value) { $queuesObj.value.Count } else { 0 }

        # -------------------------
        # Metrics - management plane metrics
        # -------------------------
        $metricsUri = "https://management.azure.com$($item.Id)/providers/microsoft.insights/metrics?api-version=2018-01-01&metricnames=UsedCapacity,Transactions,SuccessE2ELatency,SuccessServerLatency,Availability"
        $metricsObj = AzRestGet -uri $metricsUri

        $usedGB = 0; $transactions = 0; $e2e = 0; $server = 0; $avail = 0
        if ($metricsObj -and $metricsObj.value) {
            foreach ($m in $metricsObj.value) {
                $last = $m.timeseries | ForEach-Object { $_.data } | ForEach-Object { $_ | Select-Object -Last 1 } | Select-Object -First 1
                switch ($m.name.value) {
                    "UsedCapacity" { if ($last.average -ne $null) { $usedGB = [math]::Round(($last.average / 1GB),2) } elseif ($last.total -ne $null) { $usedGB = [math]::Round(($last.total / 1GB),2) } }
                    "Transactions" { if ($last.total -ne $null) { $transactions = [math]::Round($last.total,0) } }
                    "SuccessE2ELatency" { if ($last.average -ne $null) { $e2e = [math]::Round($last.average,2) } }
                    "SuccessServerLatency" { if ($last.average -ne $null) { $server = [math]::Round($last.average,2) } }
                    "Availability" { if ($last.average -ne $null) { $avail = [math]::Round($last.average,2) } }
                }
            }
        }

        # allocatedGB attempt via ProvisionedCapacity metric (management)
        $allocGB = 0
        try {
            $allocUri = "https://management.azure.com$($item.Id)/providers/microsoft.insights/metrics?api-version=2018-01-01&metricnames=ProvisionedCapacity"
            $allocObj = AzRestGet -uri $allocUri
            if ($allocObj -and $allocObj.value -and $allocObj.value.Count -gt 0) {
                $last = $allocObj.value[0].timeseries | ForEach-Object { $_.data } | ForEach-Object { $_ | Select-Object -Last 1 } | Select-Object -First 1
                if ($last.average -ne $null) { $allocGB = [math]::Round(($last.average / 1GB),2) }
            }
        } catch {}

        if ($allocGB -eq 0) {
            $allocGB = if ($item.SKU -like "*Premium*") { 1024 } else { 5120 }
        }

        $utilPercent = if ($allocGB -gt 0) { [math]::Round(($usedGB / $allocGB) * 100, 2) } else { 0 }

        # ---------- Write row atomically (append to CSV and checkpoint) ----------
        $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")
        $row = "$timestamp,$($item.SubscriptionName),$($item.SubscriptionId),$($item.ResourceGroup),$($item.Name),$($item.Location),$($item.SKU),$($item.Kind),$($item.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$allocGB,$utilPercent,$transactions,$e2e,$server,$avail"

        # append to CSV
        $row | Out-File -FilePath $CsvTemp -Append -Encoding UTF8

        # append checkpoint (single key)
        Add-Content -Path $Checkpoint -Value $key
        $Completed.Add($key) | Out-Null

        return $row
    } catch {
        $err = "$(Get-Date -Format o) [ERROR] $($item.SubscriptionName)/$($item.Name): $($_.Exception.Message)"
        Add-Content -Path $LogFile -Value $err
        return $null
    }
}

# -------------------------------------------------------------------------
# Run workers using Start-ThreadJob with throttling
# -------------------------------------------------------------------------
# batch size (number of concurrent thread-jobs) — tune for your environment
$throttle = 10
$total = $storageList.Count
$processed = 0

for ($i = 0; $i -lt $storageList.Count; $i += $throttle) {
    $batch = $storageList[$i..([math]::Min($i + $throttle - 1, $storageList.Count - 1))]

    $jobs = @()
    foreach ($item in $batch) {
        $jobs += Start-ThreadJob -ScriptBlock { param($it) Process-StorageAccount -item $it } -ArgumentList ($item)
    }

    # progress bar per subscription (estimate)
    while ($jobs.State -contains 'Running') {
        $completedJobs = ($jobs | Where-Object { $_.State -eq 'Completed' }).Count
        $runningJobs = ($jobs | Where-Object { $_.State -eq 'Running' }).Count
        $processedSoFar = $Completed.Count
        $percent = [int](($processedSoFar / $total) * 100)
        Write-Progress -Activity "Processing storage accounts" -Status "Processed: $processedSoFar / $total — Running: $runningJobs" -PercentComplete $percent
        Start-Sleep -Seconds 2
        $jobs = $jobs | Where-Object { $_.State -ne 'Failed' -and $_.State -ne 'Completed' -or $_.State -eq 'Running' } + ($jobs | Where-Object { $_.State -eq 'Completed' })
    }

    # collect outputs (drain)
    $out = Receive-Job -Job $jobs -Wait -AutoRemoveJob
    $processed += ($out | Measure-Object).Count
}

# Finalize: copy temp to final CSV
Copy-Item -Path $CsvTemp -Destination $CsvFinal -Force

# Export to Excel if ImportExcel is available
if (Get-Module -ListAvailable -Name ImportExcel) {
    Import-Csv -Path $CsvFinal | Export-Excel -Path $ExcelOut -WorksheetName "StorageReport" -AutoSize -BoldTopRow
    Write-Host "Excel exported: $ExcelOut" -ForegroundColor Green
} else {
    Write-Host "ImportExcel module not found — skipping Excel export. Install-Module ImportExcel to enable." -ForegroundColor Yellow
}

Write-Host "`nDone. CSV: $CsvFinal  Log: $LogFile  Checkpoint: $Checkpoint" -ForegroundColor Green
