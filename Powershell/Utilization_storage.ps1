<#
.SYNOPSIS
  Generates a 3-month Azure Storage growth report per subscription.
  Saves progress so that you can safely abort/resume later.
#>

# ==============================
# Configuration
# ==============================
$subListPath = "sub.txt"                      # File containing subscription IDs or names
$outputFile  = "StorageGrowthReport.csv"      # Report output file path
$growthLimit = 300                            # GB threshold
$timeGrain   = New-TimeSpan -Days 1
$startTime   = (Get-Date).AddMonths(-3)
$endTime     = Get-Date

# ==============================
# Connect and load existing report
# ==============================
Connect-AzAccount -ErrorAction Stop

if (Test-Path $outputFile) {
    $existingReport = Import-Csv $outputFile
    Write-Host "Resuming... Found $($existingReport.Count) existing records."
} else {
    $existingReport = @()
}

$processedStorages = $existingReport | ForEach-Object {
    "$($_.Subscription)-$($_.StorageAccount)"
}

# ==============================
# Read subscription list
# ==============================
$subscriptions = Get-Content $subListPath | Where-Object { $_ -and $_.Trim() -ne "" }

foreach ($sub in $subscriptions) {
    try {
        Write-Host "`n--- Processing subscription: $sub ---" -ForegroundColor Cyan
        Set-AzContext -Subscription $sub -ErrorAction Stop

        $storages = Get-AzStorageAccount
        foreach ($storage in $storages) {
            $key = "$sub-$($storage.StorageAccountName)"

            if ($processedStorages -contains $key) {
                Write-Host "⏩ Skipping (already processed): $($storage.StorageAccountName)"
                continue
            }

            Write-Host "🔍 Checking storage: $($storage.StorageAccountName)"

            try {
                $metrics = Get-AzMetric -ResourceId $storage.Id `
                    -MetricName "UsedCapacity" `
                    -StartTime $startTime `
                    -EndTime $endTime `
                    -TimeGrain $timeGrain `
                    -ErrorAction SilentlyContinue `
                    -WarningAction SilentlyContinue

                if ($metrics) {
                    $values = $metrics.Data | Where-Object { $_.Average -ne $null } | Sort-Object TimeStamp
                    if ($values.Count -gt 1) {
                        $first = $values[0].Average / 1GB
                        $last = $values[-1].Average / 1GB
                        $growth = $last - $first

                        if ($growth -gt $growthLimit) {
                            $record = [pscustomobject]@{
                                Subscription    = $sub
                                StorageAccount  = $storage.StorageAccountName
                                Location        = $storage.Location
                                GrowthGB        = [math]::Round($growth, 2)
                                StartGB         = [math]::Round($first, 2)
                                EndGB           = [math]::Round($last, 2)
                                LastChecked     = (Get-Date)
                            }

                            $record | Export-Csv $outputFile -Append -NoTypeInformation
                            $processedStorages += $key

                            Write-Host "✅ Added to report: $($storage.StorageAccountName) | Growth: $([math]::Round($growth,2)) GB"
                        }
                    }
                }
            }
            catch {
                Write-Warning "⚠️ Failed to get metrics for $($storage.StorageAccountName): $_"
            }
        }
    }
    catch {
        Write-Warning "⚠️ Error in subscription $sub: $_"
    }

    # Flush progress after each subscription
    Write-Host "✅ Completed subscription: $sub"
}

Write-Host "`n🎯 Final report saved to $outputFile"
