<#
.SYNOPSIS
Fetches all Azure subscriptions and displays only the "ServiceClass" tag (if present).

.DESCRIPTION
This script connects to Azure, iterates over all subscriptions, and retrieves
the value of the tag named "ServiceClass" if it exists. Results are shown in table
format and also exported to CSV.
#>

# Connect to Azure
Connect-AzAccount -ErrorAction Stop

# Get all subscriptions visible to the logged-in user
$subscriptions = Get-AzSubscription

# Prepare output array
$results = @()

Write-Host "🔍 Checking 'ServiceClass' tag for $($subscriptions.Count) subscriptions..." -ForegroundColor Cyan

foreach ($sub in $subscriptions) {
    try {
        # Get subscription details including tags
        $subDetails = Get-AzSubscription -SubscriptionId $sub.Id

        $serviceClassTag = $null
        if ($subDetails.Tags.ContainsKey("ServiceClass")) {
            $serviceClassTag = $subDetails.Tags["ServiceClass"]
        } else {
            $serviceClassTag = "Not Assigned"
        }

        $results += [PSCustomObject]@{
            SubscriptionName = $subDetails.Name
            SubscriptionId   = $subDetails.Id
            TenantId         = $subDetails.TenantId
            State            = $subDetails.State
            ServiceClass     = $serviceClassTag
        }

        Write-Host "✅ Processed: $($subDetails.Name) - ServiceClass: $serviceClassTag" -ForegroundColor Green
    }
    catch {
        Write-Warning "⚠️ Failed to fetch tags for subscription: $($sub.Name)"
    }
}

# Display output
$results | Format-Table -AutoSize

# Export results to CSV
$outputPath = "$env:USERPROFILE\Documents\Azure_ServiceClass_Tag_Report.csv"
$results | Export-Csv -Path $outputPath -NoTypeInformation -Force

Write-Host "`n📁 Report exported to: $outputPath" -ForegroundColor Yellow
