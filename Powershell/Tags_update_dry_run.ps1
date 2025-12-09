<#

DRY RUN ONLY – NO CHANGES
 
Logic:

1) Get subscription-level ServiceClass tag.

2) For each Resource Group in the subscription:

     - If RG.ServiceClass missing/different from subscription -> mark RG for Add/Update.

3) For each resource in each RG:

     - Assume RG will have ServiceClass = subscription ServiceClass (post-alignment).

     - If resource.ServiceClass missing/different from RG target -> mark resource for Add/Update.
 
Outputs:

- RG-level dry-run CSV

- Resource-level dry-run CSV
 
Additional columns added:

- RGServiceClassCurrent  -> current ServiceClass on the RG

- RGServiceClassNew      -> target ServiceClass on the RG (same as subscription ServiceClass)

#>
 
param(

    # Subscription to process. If not provided, uses current Az context subscription.

    [string]$SubscriptionId,
 
    # Folder where CSV reports will be saved

    [string]$OutputFolder = "C:\AzureReports"

)
 
# -------- Ensure Az context --------

$ctx = Get-AzContext -ErrorAction SilentlyContinue

if (-not $ctx) {

    throw "No Az context found. Please run Connect-AzAccount before executing this script."

}
 
if (-not $SubscriptionId) {

    $SubscriptionId = $ctx.Subscription.Id

}
 
# -------- Get subscription + tag --------

try {

    $sub = Get-AzSubscription -SubscriptionId $SubscriptionId -ErrorAction Stop

} catch {

    throw "Unable to get subscription $SubscriptionId. Check that it exists and you have access."

}
 
Write-Host "Processing subscription: $($sub.Name) ($($sub.Id))" -ForegroundColor Cyan
 
$subTags = $sub.Tags

if (-not $subTags -or -not $subTags.ContainsKey("ServiceClass")) {

    throw "Subscription $SubscriptionId does not have a 'ServiceClass' tag. Please add it at subscription level first."

}
 
$subscriptionServiceClass = $subTags["ServiceClass"]

Write-Host "Subscription ServiceClass = '$subscriptionServiceClass'" -ForegroundColor Yellow
 
# Switch context to this subscription

Set-AzContext -SubscriptionId $SubscriptionId -ErrorAction Stop | Out-Null
 
# -------- Get all RGs --------

Write-Host "Getting resource groups in subscription..." -ForegroundColor Cyan

try {

    $resourceGroups = Get-AzResourceGroup -ErrorAction Stop

} catch {

    throw "Failed to get resource groups in subscription $SubscriptionId. Check your permissions."

}
 
if (-not $resourceGroups -or $resourceGroups.Count -eq 0) {

    Write-Host "No resource groups found in subscription $SubscriptionId." -ForegroundColor Yellow

    return

}
 
$rgChanges       = @()

$resourceChanges = @()
 
foreach ($rg in $resourceGroups) {
 
    $rgName    = $rg.ResourceGroupName

    $rgTags    = $rg.Tags

    $rgCurrent = $null
 
    if ($rgTags -and $rgTags.ContainsKey("ServiceClass")) {

        $rgCurrent = $rgTags["ServiceClass"]

    }
 
    # Target for RG is always subscription ServiceClass

    $rgTarget = $subscriptionServiceClass
 
    if ($rgCurrent -ne $rgTarget) {

        $rgAction = if ($null -eq $rgCurrent) { "Add" } else { "Update" }
 
        $rgChanges += [PSCustomObject]@{

            Scope                    = "ResourceGroup"

            SubscriptionId           = $sub.Id

            SubscriptionName         = $sub.Name

            SubscriptionServiceClass = $subscriptionServiceClass

            ResourceGroup            = $rgName

            RGServiceClassCurrent    = $rgCurrent          # NEW

            RGServiceClassNew        = $rgTarget           # NEW

            OldServiceClass          = $rgCurrent

            NewServiceClass          = $rgTarget

            

            

            Action                   = $rgAction

        }

    }
 
    Write-Host " RG: $rgName – collecting resources..." -ForegroundColor DarkGray
 
    try {

        $resources = Get-AzResource -ResourceGroupName $rgName -ErrorAction Stop

    } catch {

        Write-Warning "   Failed to get resources in RG $rgName. Skipping this RG for resource-level analysis."

        continue

    }
 
    if (-not $resources -or $resources.Count -eq 0) {

        continue

    }
 
    # For resources, we assume RG will end up with ServiceClass = subscriptionServiceClass

    $resourceTargetServiceClass = $rgTarget
 
    foreach ($res in $resources) {
 
        $currentTags  = $res.Tags

        $currentValue = $null
 
        if ($currentTags -and $currentTags.ContainsKey("ServiceClass")) {

            $currentValue = $currentTags["ServiceClass"]

        }
 
        # If resource ServiceClass differs from the (target) RG ServiceClass -> would change

        if ($currentValue -ne $resourceTargetServiceClass) {
 
            $resAction = if ($null -eq $currentValue) { "Add" } else { "Update" }
 
            $resourceChanges += [PSCustomObject]@{

                Scope                    = "Resource"

                SubscriptionId           = $sub.Id

                SubscriptionName         = $sub.Name

                SubscriptionServiceClass = $subscriptionServiceClass

                ResourceGroup            = $rgName

                RGServiceClassCurrent    = $rgCurrent          # NEW

                RGServiceClassNew        = $rgTarget           # NEW

                ResourceName             = $res.Name

                ResourceType             = $res.ResourceType

                ResourceId               = $res.ResourceId

                OldServiceClass          = $currentValue

                NewServiceClass          = $resourceTargetServiceClass

                

                

                Action                   = $resAction

            }

        }

    }

}
 
# -------- Export reports --------
 
if (-not (Test-Path -Path $OutputFolder)) {

    New-Item -Path $OutputFolder -ItemType Directory | Out-Null

}
 
$timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
 
if ($rgChanges.Count -gt 0) {

    $rgCsvName = "ServiceClass_DryRun_RGLevel_Sub_${SubscriptionId}_$timestamp.csv"

    $rgCsvPath = Join-Path $OutputFolder $rgCsvName

    $rgChanges | Export-Csv -Path $rgCsvPath -NoTypeInformation -Encoding UTF8

    Write-Host "`nRG-level dry run: $($rgChanges.Count) resource groups would be changed." -ForegroundColor Green

    Write-Host "RG-level report exported to: $rgCsvPath" -ForegroundColor Cyan

} else {

    Write-Host "`nRG-level dry run: All resource groups already aligned to subscription ServiceClass." -ForegroundColor Green

}
 
if ($resourceChanges.Count -gt 0) {

    $resCsvName = "ServiceClass_DryRun_ResourceLevel_Sub_${SubscriptionId}_$timestamp.csv"

    $resCsvPath = Join-Path $OutputFolder $resCsvName

    $resourceChanges | Export-Csv -Path $resCsvPath -NoTypeInformation -Encoding UTF8

    Write-Host "`nResource-level dry run: $($resourceChanges.Count) resources would be changed." -ForegroundColor Green

    Write-Host "Resource-level report exported to: $resCsvPath" -ForegroundColor Cyan

} else {

    Write-Host "`nResource-level dry run: All resources already aligned with their RG/Subscription ServiceClass." -ForegroundColor Green

}
 
Write-Host "`nDRY RUN ONLY — No tags were modified." -ForegroundColor Magenta

 