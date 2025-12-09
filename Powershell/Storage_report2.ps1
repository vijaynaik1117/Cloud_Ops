# ======================================================================
#          REST API–BASED PARALLEL STORAGE METRIC REPORT
# ======================================================================

$ReportDir  = "C:\Reports"
$ReportFile = "$ReportDir\StorageMetrics_REST.csv"

if (!(Test-Path $ReportDir)) {
    New-Item -Path $ReportDir -ItemType Directory | Out-Null
}

# CSV HEADER
"Timestamp,Subscription,ResourceGroup,StorageAccount,Location,SKU,Kind,AccessTier,ContainerCount,BlobCount,FileShareCount,TableCount,QueueCount,UsedCapacityGB,Transactions,SuccessE2ELatencyMs,SuccessServerLatencyMs,AvailabilityPercent" |
    Out-File $ReportFile -Encoding UTF8


# Get token that threads can reuse
$profile = [Microsoft.Azure.Commands.Common.Authentication.Abstractions.AzureRmProfileProvider]::Instance.Profile
$token   = (Get-AzAccessToken).Token


# -------------------- REST CALL FUNCTION --------------------
$RestBlock = {
    param($subscriptionId, $subName, $sa, $token)

    Import-Module Az.Storage

    # Auth header for REST calls
    $authHeader = @{
        Authorization = "Bearer $token"
        "Content-Type" = "application/json"
    }

    $ctx = $sa.Context
    $rg  = $sa.ResourceGroupName
    $location = $sa.Location

    # =====================================================================
    # ENUMERATIONS (Containers, Blobs, Queues, Files, Tables)
    # =====================================================================

    try {
        $containers = Get-AzStorageContainer -Context $ctx -ErrorAction SilentlyContinue
        $containerCount = $containers.Count
    } catch { $containerCount = 0; $containers = @() }

    $blobCount = 0
    foreach ($c in $containers) {
        try {
            $blobCount += (Get-AzStorageBlob -Context $ctx -Container $c.Name).Count
        } catch {}
    }

    try { $fileShareCount = (Get-AzStorageShare -Context $ctx).Count } catch { $fileShareCount = 0 }
    try { $tableCount     = (Get-AzStorageTable -Context $ctx).Count } catch { $tableCount = 0 }
    try { $queueCount     = (Get-AzStorageQueue -Context $ctx).Count } catch { $queueCount = 0 }


    # =====================================================================
    # REST API CALL FOR METRICS  (SUPER FAST)
    # =====================================================================
    $metricsBase = "https://management.azure.com"
    $resourceId  = "/subscriptions/$subscriptionId/resourceGroups/$rg/providers/Microsoft.Storage/storageAccounts/$($sa.StorageAccountName)/blobServices/default"

    function Get-MetricREST {
        param($metricName)

        $uri = "$($using:metricsBase)$resourceId/providers/microsoft.insights/metrics?api-version=2018-01-01&metricnames=$metricName&timespan=PT1H"
        try {
            $resp = Invoke-RestMethod -Uri $uri -Headers $authHeader -Method Get -ErrorAction Stop
            return $resp.value[0].timeseries[0].data | Sort-Object timeStamp -Desc | Select-Object -First 1
        } catch {
            return $null
        }
    }

    $mUsed   = Get-MetricREST "UsedCapacity"
    $mTxn    = Get-MetricREST "Transactions"
    $mE2E    = Get-MetricREST "SuccessE2ELatency"
    $mServer = Get-MetricREST "SuccessServerLatency"
    $mAvail  = Get-MetricREST "Availability"


    # =====================================================================
    # FORMAT METRIC VALUES
    # =====================================================================

    $usedGB = if ($mUsed.Average) { [math]::Round($mUsed.Average/1GB, 2) } else { 0 }
    $txn    = [math]::Round($mTxn.Total, 0)
    $e2e    = [math]::Round($mE2E.Average, 2)
    $server = [math]::Round($mServer.Average, 2)
    $avail  = [math]::Round($mAvail.Average, 2)


    # =====================================================================
    # CSV OUTPUT
    # =====================================================================
    $timestamp = (Get-Date).ToString("yyyy-MM-dd HH:mm:ss")

    "$timestamp,$subName,$rg,$($sa.StorageAccountName),$location,$($sa.Sku.Name),$($sa.Kind),$($sa.AccessTier),$containerCount,$blobCount,$fileShareCount,$tableCount,$queueCount,$usedGB,$txn,$e2e,$server,$avail"
}

# ======================================================================
# MAIN EXECUTION — PARALLEL LOOP
# ======================================================================

Connect-AzAccount -UseDeviceAuthentication | Out-Null
$subs = Get-AzSubscription

foreach ($sub in $subs) {

    Write-Host "`n⚡ Processing Subscription: $($sub.Name)" -ForegroundColor Cyan
    Set-AzContext -Subscription $sub.Id | Out-Null

    $sas = Get-AzStorageAccount

    $sas | ForEach-Object -Parallel $RestBlock `
        -ThrottleLimit 10 `
        -ArgumentList $sub.Id, $sub.Name, $token |
        ForEach-Object {
            Add-Content -Path $ReportFile -Value $_
        }
}

Write-Host "`n🎉 REST + PARALLEL Storage Report Completed!" -ForegroundColor Green
Write-Host "📁 Output: $ReportFile"
