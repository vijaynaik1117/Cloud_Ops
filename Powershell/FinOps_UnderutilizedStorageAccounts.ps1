param(
    [Parameter(Mandatory = $true)]
    [Alias("SubscriptionId")]
    [string[]]$SubscriptionIds,

    [int]$LookbackDays = 30,

    [string]$OutputFile = "Storage_FinOps_Report.csv"
)

Connect-AzAccount | Out-Null

$results = [System.Collections.Generic.List[object]]::new()
$endTime = Get-Date
$startTime = $endTime.AddDays(-$LookbackDays)

function Get-MetricAverageValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$ResourceId,

        [Parameter(Mandatory = $true)]
        [string]$MetricName,

        [Parameter(Mandatory = $true)]
        [datetime]$StartTime,

        [Parameter(Mandatory = $true)]
        [datetime]$EndTime,

        [Parameter(Mandatory = $true)]
        [timespan]$TimeGrain
    )

    try {
        $metric = Get-AzMetric `
            -ResourceId $ResourceId `
            -MetricName $MetricName `
            -StartTime $StartTime `
            -EndTime $EndTime `
            -TimeGrain $TimeGrain `
            -ErrorAction Stop

        if (-not $metric) {
            return $null
        }

        if ($metric.Timeseries) {
            $valuesByTimestamp = @{}

            foreach ($series in $metric.Timeseries) {
                if ($series.Data) {
                    foreach ($point in $series.Data) {
                        $metricValue = $null

                        if ($null -ne $point.Average) {
                            $metricValue = [double]$point.Average
                        }
                        elseif ($null -ne $point.Total) {
                            $metricValue = [double]$point.Total
                        }
                        elseif ($null -ne $point.Maximum) {
                            $metricValue = [double]$point.Maximum
                        }

                        if ($null -eq $metricValue) {
                            continue
                        }

                        $timestampKey = $point.TimeStamp.ToUniversalTime().ToString("o")

                        if (-not $valuesByTimestamp.ContainsKey($timestampKey)) {
                            $valuesByTimestamp[$timestampKey] = 0.0
                        }

                        $valuesByTimestamp[$timestampKey] += $metricValue
                    }
                }
            }

            $values = $valuesByTimestamp.Values
        }
        else {
            if (-not $metric.Data -or $metric.Data.Count -eq 0) {
                return $null
            }

            $values = foreach ($point in $metric.Data) {
                if ($null -ne $point.Average) {
                    $point.Average
                }
                elseif ($null -ne $point.Total) {
                    $point.Total
                }
                elseif ($null -ne $point.Maximum) {
                    $point.Maximum
                }
            }
        }

        if (-not $values -or $values.Count -eq 0) {
            return $null
        }

        return ($values | Measure-Object -Average).Average
    }
    catch {
        return $null
    }
}

function Get-AllocatedCapacityValue {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Storage,

        [Parameter(Mandatory = $true)]
        [string]$WorkloadType,

        [Parameter(Mandatory = $true)]
        [datetime]$StartTime,

        [Parameter(Mandatory = $true)]
        [datetime]$EndTime
    )

    switch ($WorkloadType) {
        "Premium Blob" {
            return Get-MetricAverageValue `
                -ResourceId "$($Storage.Id)/blobServices/default" `
                -MetricName "BlobProvisionedSize" `
                -StartTime $StartTime `
                -EndTime $EndTime `
                -TimeGrain ([timespan]::FromHours(1))
        }
        "Premium Files" {
            return Get-MetricAverageValue `
                -ResourceId "$($Storage.Id)/fileServices/default" `
                -MetricName "FileShareCapacityQuota" `
                -StartTime $StartTime `
                -EndTime $EndTime `
                -TimeGrain ([timespan]::FromHours(1))
        }
        default {
            return $null
        }
    }
}

function Get-CurrentPremiumFilesCapacityTotals {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Storage
    )

    $shareQuotaGiBTotal = 0.0
    $shareUsageBytesTotal = 0.0

    try {
        $shares = Get-AzRmStorageShare -StorageAccount $Storage -ErrorAction Stop

        foreach ($share in $shares) {
            $shareDetails = Get-AzRmStorageShare `
                -StorageAccount $Storage `
                -Name $share.Name `
                -GetShareUsage `
                -ErrorAction Stop

            if ($null -ne $shareDetails.QuotaGiB) {
                $shareQuotaGiBTotal += [double]$shareDetails.QuotaGiB
            }

            if ($null -ne $shareDetails.ShareUsageBytes) {
                $shareUsageBytesTotal += [double]$shareDetails.ShareUsageBytes
            }
        }

        return @{
            AllocatedCapacityBytes = $shareQuotaGiBTotal * 1GB
            UsedCapacityBytes      = $shareUsageBytesTotal
        }
    }
    catch {
        return $null
    }
}

function Get-AllocatedCapacityMetricName {
    param(
        [Parameter(Mandatory = $true)]
        [string]$WorkloadType
    )

    switch ($WorkloadType) {
        "Premium Blob" {
            return "BlobProvisionedSize"
        }
        "Premium Files" {
            return "Current file share quota total"
        }
        default {
            return "Not available for this workload type"
        }
    }
}

function Get-WorkloadType {
    param(
        [string]$Kind,
        [string]$SkuName
    )

    if ($Kind -eq "FileStorage") {
        return "Premium Files"
    }

    if ($Kind -eq "BlockBlobStorage") {
        return "Premium Blob"
    }

    if ($SkuName -match "Premium") {
        return "Premium Storage"
    }

    return "Storage"
}

function Get-UsageProfile {
    param(
        [double]$AvgTransactions,
        [double]$CapacityGB
    )

    if ($AvgTransactions -ge 10000 -and $CapacityGB -lt 1024) {
        return "Transaction-heavy"
    }

    if ($CapacityGB -ge 1024 -and $AvgTransactions -lt 5000) {
        return "Capacity-heavy"
    }

    if ($AvgTransactions -ge 10000 -and $CapacityGB -ge 1024) {
        return "Mixed heavy"
    }

    return "Balanced or low"
}

function Get-Recommendation {
    param(
        [string]$WorkloadType,
        [string]$UsageProfile,
        [double]$AvgTransactions,
        [double]$AvgIngressBytes,
        [double]$AvgEgressBytes,
        [double]$CapacityGB
    )

    switch ($WorkloadType) {
        "Premium Blob" {
            switch ($UsageProfile) {
                "Transaction-heavy" {
                    return @{
                        Recommendation = "Premium Blob likely justified"
                        Justification  = "Blob workload shows high transaction intensity relative to stored capacity"
                    }
                }
                "Capacity-heavy" {
                    return @{
                        Recommendation = "Review downgrade to Standard Hot or Cool"
                        Justification  = "Blob workload is storing a lot of data with relatively low transaction volume"
                    }
                }
                "Mixed heavy" {
                    return @{
                        Recommendation = "Premium Blob may be justified"
                        Justification  = "Blob workload is both capacity-heavy and transaction-heavy; validate latency and throughput requirements"
                    }
                }
                default {
                    if ($AvgTransactions -lt 1000 -and $AvgIngressBytes -lt 1MB -and $AvgEgressBytes -lt 1MB) {
                        return @{
                            Recommendation = "Review downgrade to Standard Hot"
                            Justification  = "Blob workload shows very low utilization over the review period"
                        }
                    }

                    return @{
                        Recommendation = "Manual review for Blob tiering"
                        Justification  = "Blob workload is not clearly premium-justified or clearly overprovisioned"
                    }
                }
            }
        }

        "Premium Files" {
            switch ($UsageProfile) {
                "Transaction-heavy" {
                    return @{
                        Recommendation = "Premium Files likely justified"
                        Justification  = "File workload appears transaction-intensive; premium file performance may be needed"
                    }
                }
                "Capacity-heavy" {
                    return @{
                        Recommendation = "Review Premium Files sizing"
                        Justification  = "File workload is capacity-heavy with lower transaction activity; verify whether premium performance is still required"
                    }
                }
                "Mixed heavy" {
                    return @{
                        Recommendation = "Premium Files likely justified"
                        Justification  = "File workload has both high capacity and high activity; validate against IOPS and throughput requirements"
                    }
                }
                default {
                    if ($AvgTransactions -lt 1000 -and $AvgIngressBytes -lt 1MB -and $AvgEgressBytes -lt 1MB) {
                        return @{
                            Recommendation = "Review Premium Files necessity"
                            Justification  = "File workload has very low observed utilization, but downgrade options should be validated carefully"
                        }
                    }

                    return @{
                        Recommendation = "Manual review for Premium Files"
                        Justification  = "File workloads need workload-level validation before changing performance tier"
                    }
                }
            }
        }

        default {
            if ($UsageProfile -eq "Transaction-heavy") {
                return @{
                    Recommendation = "Premium tier may be justified"
                    Justification  = "Observed workload is transaction-heavy; validate latency and throughput requirements"
                }
            }

            if ($UsageProfile -eq "Capacity-heavy") {
                return @{
                    Recommendation = "Review premium tier necessity"
                    Justification  = "Observed workload is capacity-heavy with lower transaction volume"
                }
            }

            if ($AvgTransactions -lt 1000 -and $AvgIngressBytes -lt 1MB -and $AvgEgressBytes -lt 1MB) {
                return @{
                    Recommendation = "Possible downgrade review"
                    Justification  = "Low observed utilization"
                }
            }

            return @{
                Recommendation = "Manual review required"
                Justification  = "Workload type or usage pattern is not specific enough for automated recommendation"
            }
        }
    }
}

$resolvedOutputFile = if ([System.IO.Path]::IsPathRooted($OutputFile)) {
    $OutputFile
}
else {
    Join-Path -Path (Get-Location) -ChildPath $OutputFile
}

foreach ($subscriptionId in $SubscriptionIds) {
    Write-Output "Switching to subscription: $subscriptionId"

    try {
        $context = Set-AzContext -SubscriptionId $subscriptionId -ErrorAction Stop
        $subscriptionName = $context.Subscription.Name
        Write-Output "Collecting storage accounts from subscription $subscriptionName ($subscriptionId) ..."
        $storageAccounts = Get-AzStorageAccount -ErrorAction Stop
    }
    catch {
        $results.Add([PSCustomObject]@{
            SubscriptionId   = $subscriptionId
            SubscriptionName = $null
            StorageAccount   = $null
            ResourceGroup    = $null
            Location         = $null
            Kind             = $null
            SKU              = $null
            WorkloadType     = "Unknown"
            UsageProfile     = "Unknown"
            ReviewWindowDays = $LookbackDays
            UsedCapacityGB   = $null
            AllocatedCapacityGB = $null
            AllocatedCapacityMetric = $null
            AvgTransactions  = $null
            AvgIngressMB     = $null
            AvgEgressMB      = $null
            Recommendation   = "Unable to assess"
            Justification    = "Subscription access or context switch failed"
            Status           = $_.Exception.Message
        }) | Out-Null

        continue
    }

    foreach ($storage in $storageAccounts) {
        $skuName = $storage.Sku.Name
        $isPremium = $skuName -like "*Premium*"

        if (-not $isPremium) {
            continue
        }

        Write-Output "Processing premium storage account: $($storage.StorageAccountName)"

        try {
            $avgTransactions = Get-MetricAverageValue -ResourceId $storage.Id -MetricName "Transactions" -StartTime $startTime -EndTime $endTime -TimeGrain ([timespan]::FromHours(1))
            $avgIngress      = Get-MetricAverageValue -ResourceId $storage.Id -MetricName "Ingress" -StartTime $startTime -EndTime $endTime -TimeGrain ([timespan]::FromHours(1))
            $avgEgress       = Get-MetricAverageValue -ResourceId $storage.Id -MetricName "Egress" -StartTime $startTime -EndTime $endTime -TimeGrain ([timespan]::FromHours(1))

            $avgTransactions = if ($null -ne $avgTransactions) { [double]$avgTransactions } else { 0 }
            $avgIngress      = if ($null -ne $avgIngress) { [double]$avgIngress } else { 0 }
            $avgEgress       = if ($null -ne $avgEgress) { [double]$avgEgress } else { 0 }

            $workloadType = Get-WorkloadType -Kind $storage.Kind -SkuName $skuName
            $allocatedCapacityMetric = Get-AllocatedCapacityMetricName -WorkloadType $workloadType
            $usedCapacityBytes = $null
            $allocatedCapacityBytes = $null

            if ($workloadType -eq "Premium Files") {
                $currentCapacityTotals = Get-CurrentPremiumFilesCapacityTotals -Storage $storage

                if ($null -ne $currentCapacityTotals) {
                    $usedCapacityBytes = [double]$currentCapacityTotals.UsedCapacityBytes
                    $allocatedCapacityBytes = [double]$currentCapacityTotals.AllocatedCapacityBytes
                }
            }
            else {
                $avgUsedCapacity = Get-MetricAverageValue -ResourceId $storage.Id -MetricName "UsedCapacity" -StartTime $startTime -EndTime $endTime -TimeGrain ([timespan]::FromDays(1))
                $avgAllocatedCapacity = Get-AllocatedCapacityValue -Storage $storage -WorkloadType $workloadType -StartTime $startTime -EndTime $endTime

                $usedCapacityBytes = if ($null -ne $avgUsedCapacity) { [double]$avgUsedCapacity } else { 0 }
                $allocatedCapacityBytes = if ($null -ne $avgAllocatedCapacity) { [double]$avgAllocatedCapacity } else { $null }
            }

            $usedCapacityGB = if ($null -ne $usedCapacityBytes) { [math]::Round($usedCapacityBytes / 1GB, 2) } else { $null }
            $allocatedCapacityGB = if ($null -ne $allocatedCapacityBytes) { [math]::Round($allocatedCapacityBytes / 1GB, 2) } else { $null }

            $usageProfile = Get-UsageProfile -AvgTransactions $avgTransactions -CapacityGB $usedCapacityGB

            $decision = Get-Recommendation `
                -WorkloadType $workloadType `
                -UsageProfile $usageProfile `
                -AvgTransactions $avgTransactions `
                -AvgIngressBytes $avgIngress `
                -AvgEgressBytes $avgEgress `
                -CapacityGB $usedCapacityGB

            $results.Add([PSCustomObject]@{
                SubscriptionId   = $subscriptionId
                SubscriptionName = $subscriptionName
                StorageAccount   = $storage.StorageAccountName
                ResourceGroup    = $storage.ResourceGroupName
                Location         = $storage.Location
                Kind             = $storage.Kind
                SKU              = $skuName
                WorkloadType     = $workloadType
                UsageProfile     = $usageProfile
                ReviewWindowDays = $LookbackDays
                UsedCapacityGB   = $usedCapacityGB
                AllocatedCapacityGB = $allocatedCapacityGB
                AllocatedCapacityMetric = $allocatedCapacityMetric
                AvgTransactions  = [math]::Round($avgTransactions, 2)
                AvgIngressMB     = [math]::Round($avgIngress / 1MB, 2)
                AvgEgressMB      = [math]::Round($avgEgress / 1MB, 2)
                Recommendation   = $decision.Recommendation
                Justification    = $decision.Justification
                Status           = "Success"
            }) | Out-Null
        }
        catch {
            $results.Add([PSCustomObject]@{
                SubscriptionId   = $subscriptionId
                SubscriptionName = $subscriptionName
                StorageAccount   = $storage.StorageAccountName
                ResourceGroup    = $storage.ResourceGroupName
                Location         = $storage.Location
                Kind             = $storage.Kind
                SKU              = $skuName
                WorkloadType     = "Unknown"
                UsageProfile     = "Unknown"
                ReviewWindowDays = $LookbackDays
                UsedCapacityGB   = $null
                AllocatedCapacityGB = $null
                AllocatedCapacityMetric = $null
                AvgTransactions  = $null
                AvgIngressMB     = $null
                AvgEgressMB      = $null
                Recommendation   = "Unable to assess"
                Justification    = "Metric collection failed"
                Status           = $_.Exception.Message
            }) | Out-Null
        }
    }
}

$results |
    Sort-Object SubscriptionName, WorkloadType, UsageProfile, StorageAccount |
    Export-Csv -Path $resolvedOutputFile -NoTypeInformation -Encoding UTF8

Write-Output "Report generated: $resolvedOutputFile"
