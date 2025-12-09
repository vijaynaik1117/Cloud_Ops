<#
.SYNOPSIS
Fetches all Azure subscriptions with their associated tags.

.DESCRIPTION
This script connects to Azure, lists all subscriptions the user has access to,
and retrieves each subscription’s tags. The output is displayed in table format
and optionally exported to CSV.

#>

# ----------------------------
# 🔹 Prerequisites
# ----------------------------
# Install the Az module if not installed
# Install-Module -Name Az -AllowClobber -Force
# ----------------------------

# Connect to Azure interactively
Connect-AzAccount -ErrorAction Stop

# Get all subscriptions visible to the account
$subscriptions = Get-AzSubscription

# Prepare output array
$results = @()

Write-Host "Fetching tags for $($subscriptions.Count) subscriptions..." -ForegroundColor Cyan

foreach ($sub in $subscriptions) {
    try {
        # Set context to the current subscription
        Set-AzContext -SubscriptionId $sub.Id | Out-Null

        # Get the subscription details again (with tags)
        $subDetails = Get-AzSubscription -SubscriptionId $sub.Id

        $tagList = @()
        if ($subDetails.Tags) {
            foreach ($tag in $subDetails.Tags.GetEnumerator()) {
                $tagList += "$($tag.Key)=$($tag.Value)"
            }
        } else {
            $tagList = "No Tags"
        }

        $results += [PSCustomObject]@{
            SubscriptionName = $subDetails.Name
            SubscriptionId   = $subDetails.Id
            TenantId         = $subDetails.TenantId
            State            = $subDetails.State
            Tags             = ($tagList -join "; ")
        }

        Write-Host "✅ Processed: $($subDetails.Name)" -ForegroundColor Green
    }
    catch {
        Write-Warning "⚠️ Failed to fetch tags for subscription: $($sub.Name)"
    }
}

# Display results
$results | Format-Table -AutoSize

# Optional — export to CSV for reporting
$outputPath = "$env:USERPROFILE\Documents\Azure_Subscription_Tags.csv"
$results | Export-Csv -Path $outputPath -NoTypeInformation -Force

Write-Host "`n✅ Report exported to: $outputPath" -ForegroundColor Yellow
