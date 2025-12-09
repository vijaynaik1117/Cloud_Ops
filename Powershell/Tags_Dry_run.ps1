<#

Dry run:

- Reads ServiceClass tag from subscription (via Get-AzSubscription)

- For each resource:

    - If ServiceClass tag missing → Action = Add

    - If ServiceClass tag different → Action = Update

- Adds column: SubscriptionServiceClass

- Exports CSV report

- NO CHANGES are made

#>
 
param(

    [string]$SubscriptionId,

    [string]$OutputFolder = "C:\AzureReports"

)
 
# --- Ensure context ---

$ctx = Get-AzContext -ErrorAction SilentlyContinue

if (-not $ctx) {

    throw "No Az context found. Run Connect-AzAccount first."

}
 
if (-not $SubscriptionId) {

    $SubscriptionId = $ctx.Subscription.Id

} else {

    Set-AzContext -SubscriptionId $SubscriptionId -ErrorAction Stop | Out-Null

}
 
Write-Host "Using subscription: $SubscriptionId" -ForegroundColor Cyan
 
# --- Get subscription tags ---

try {

    $sub = Get-AzSubscription -SubscriptionId $SubscriptionId -ErrorAction Stop

} catch {

    throw "Unable to get subscription tags. Provide valid SubscriptionId."

}
 
$subTags = $sub.Tags
 
if (-not $subTags -or -not $subTags.ContainsKey("ServiceClass")) {

    throw "Subscription does not contain ServiceClass tag. Add it first."

}
 
$subscriptionServiceClass = $subTags["ServiceClass"]
 
Write-Host "Subscription ServiceClass = '$subscriptionServiceClass'" -ForegroundColor Yellow
 
# --- Get all resources ---

Write-Host "Collecting resources in subscription..." -ForegroundColor Cyan
 
$resources = Get-AzResource -ErrorAction Stop

$changes = @()
 
foreach ($res in $resources) {
 
    $currentTags = $res.Tags

    $currentValue = $null
 
    if ($currentTags -and $currentTags.ContainsKey("ServiceClass")) {

        $currentValue = $currentTags["ServiceClass"]

    }
 
    if ($currentValue -ne $subscriptionServiceClass) {
 
        $action = if ($null -eq $currentValue) { "Add" } else { "Update" }
 
        $changes += [PSCustomObject]@{

            SubscriptionId             = $SubscriptionId

            SubscriptionServiceClass   = $subscriptionServiceClass   # <--- NEW COLUMN

            ResourceGroup              = $res.ResourceGroupName

            ResourceName               = $res.Name

            ResourceType               = $res.ResourceType

            ResourceId                 = $res.ResourceId

            OldServiceClass            = $currentValue

            NewServiceClass            = $subscriptionServiceClass

            Action                     = $action

        }

    }

}
 
# --- Export report ---

if ($changes.Count -eq 0) {

    Write-Host "Dry run: All resources already aligned." -ForegroundColor Green

}

else {

    Write-Host "Dry run: $($changes.Count) resources would be updated." -ForegroundColor Green
 
    if (-not (Test-Path -Path $OutputFolder)) {

        New-Item -Path $OutputFolder -ItemType Directory | Out-Null

    }
 
    $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'

    $csvName   = "ServiceClass_DryRun_${SubscriptionId}_$timestamp.csv"

    $csvPath   = Join-Path $OutputFolder $csvName
 
    $changes | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8
 
    Write-Host "Report exported to: $csvPath" -ForegroundColor Cyan

}
 
Write-Host "`nDRY RUN ONLY — No tags changed." -ForegroundColor Magenta

 