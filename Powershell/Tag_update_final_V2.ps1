<#

REAL APPLY – ONE SUBSCRIPTION (SUB → RG → RESOURCES)

Uses Set-AzResourceGroup (NO FORCE) and Set-AzResource (WITH FORCE)

Outputs ONLY ONE CSV containing both RG + Resource changes.

#>
 
param(

    [string]$SubscriptionId,

    [string]$OutputFolder = "C:\AzureReports"

)
 
# -------- Ensure Context --------

$ctx = Get-AzContext -ErrorAction SilentlyContinue

if (-not $ctx) { throw "Run Connect-AzAccount first." }
 
if (-not $SubscriptionId) { $SubscriptionId = $ctx.Subscription.Id }
 
# -------- Get Subscription Tags --------

$sub = Get-AzSubscription -SubscriptionId $SubscriptionId -ErrorAction Stop

$subTags = $sub.Tags
 
if (-not $subTags -or -not $subTags.ContainsKey("ServiceClass")) {

    throw "Subscription does NOT have ServiceClass tag. Add it first."

}
 
$subscriptionServiceClass = $subTags["ServiceClass"]

Write-Host "Subscription ServiceClass = $subscriptionServiceClass" -ForegroundColor Yellow
 
# Switch subscription

Set-AzContext -SubscriptionId $SubscriptionId | Out-Null
 
# Ensure output folder

if (-not (Test-Path $OutputFolder)) {

    New-Item -ItemType Directory -Path $OutputFolder | Out-Null

}
 
$changes = @() # Single combined log
 
# =========================================================

# PHASE 1 — APPLY TAG TO RESOURCE GROUPS

# =========================================================

Write-Host "`nPHASE 1: Updating Resource Groups..." -ForegroundColor Cyan
 
$resourceGroups = Get-AzResourceGroup
 
foreach ($rg in $resourceGroups) {
 
    $rgName = $rg.ResourceGroupName

    $rgTags = $rg.Tags

    $rgCurrent = $null
 
    if ($rgTags -and $rgTags.ContainsKey("ServiceClass")) {

        $rgCurrent = $rgTags["ServiceClass"]

    }
 
    $rgTarget = $subscriptionServiceClass
 
    if ($rgCurrent -eq $rgTarget) { continue }
 
    $rgAction = if ($null -eq $rgCurrent) { "Add" } else { "Update" }
 
    Write-Host " [RG $rgAction] $rgName" -ForegroundColor Cyan
 
    # Merge tags

    $newRgTags = @{}

    if ($rgTags) { $rgTags.GetEnumerator() | ForEach-Object { $newRgTags[$_.Key] = $_.Value } }

    $newRgTags["ServiceClass"] = $rgTarget
 
    # Apply tags (NO PROMPTS, NO FORCE)

    try {

        Set-AzResourceGroup -Name $rgName -Tag $newRgTags -ErrorAction Stop | Out-Null

        $result = "Success"

        $errMsg = ""

    }

    catch {

        $result = "Failed"

        $errMsg = $_.Exception.Message

        Write-Warning "Failed to update RG ${rgName}: $errMsg"

    }
 
    $changes += [PSCustomObject]@{

        Scope                    = "ResourceGroup"

        SubscriptionId           = $sub.Id

        SubscriptionName         = $sub.Name

        SubscriptionServiceClass = $subscriptionServiceClass

        ResourceGroup            = $rgName

        ResourceName             = $null

        ResourceType             = $null

        ResourceId               = "/subscriptions/$SubscriptionId/resourceGroups/$rgName"

        OldServiceClass          = $rgCurrent

        NewServiceClass          = $rgTarget

        RGServiceClassCurrent    = $rgCurrent

        RGServiceClassNew        = $rgTarget

        

        Action                   = $rgAction

        Result                   = $result

        ErrorMessage             = $errMsg

    }

}
 
# =========================================================

# PHASE 2 — APPLY TAG TO RESOURCES BASED ON RG TAG

# =========================================================

Write-Host "`nPHASE 2: Updating Resources..." -ForegroundColor Cyan
 
$resourceGroups = Get-AzResourceGroup  # refresh after RG changes
 
foreach ($rg in $resourceGroups) {
 
    $rgName = $rg.ResourceGroupName

    $rgTags = $rg.Tags
 
    if (-not $rgTags -or -not $rgTags.ContainsKey("ServiceClass")) {

        Write-Warning "RG ${rgName} missing ServiceClass after Phase 1. Skipping resources."

        continue

    }
 
    $rgServiceClass = $rgTags["ServiceClass"]
 
    Write-Host " RG: $rgName (ServiceClass = $rgServiceClass)" -ForegroundColor DarkGray
 
    $resources = Get-AzResource -ResourceGroupName $rgName
 
    foreach ($res in $resources) {
 
        $resTags = $res.Tags

        $currentValue = $null

        if ($resTags -and $resTags.ContainsKey("ServiceClass")) {

            $currentValue = $resTags["ServiceClass"]

        }
 
        if ($currentValue -eq $rgServiceClass) { continue }
 
        $resAction = if ($null -eq $currentValue) { "Add" } else { "Update" }
 
        Write-Host "   [Res $resAction] $($res.Name)" -ForegroundColor Cyan
 
        # Merge tags

        $newResTags = @{}

        if ($resTags) { $resTags.GetEnumerator() | ForEach-Object { $newResTags[$_.Key] = $_.Value } }

        $newResTags["ServiceClass"] = $rgServiceClass
 
        try {

            Set-AzResource -ResourceId $res.ResourceId -Tag $newResTags -Force -ErrorAction Stop | Out-Null

            $result = "Success"

            $errMsg = ""

        }

        catch {

            $result = "Failed"

            $errMsg = $_.Exception.Message

            Write-Warning "Failed to update $($res.ResourceId): $errMsg"

        }
 
        $changes += [PSCustomObject]@{

            Scope                    = "Resource"

            SubscriptionId           = $sub.Id

            SubscriptionName         = $sub.Name

            SubscriptionServiceClass = $subscriptionServiceClass

            ResourceGroup            = $rgName

            RGServiceClassCurrent    = $rgServiceClass

            RGServiceClassNew        = $rgServiceClass

            ResourceName             = $res.Name

            ResourceType             = $res.ResourceType

            ResourceId               = $res.ResourceId

            OldServiceClass          = $currentValue

            NewServiceClass          = $rgServiceClass

            

            

            Action                   = $resAction

            Result                   = $result

            ErrorMessage             = $errMsg

        }

    }

}
 
# =========================================================

# EXPORT SINGLE CSV LOG

# =========================================================

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"

$outFile   = Join-Path $OutputFolder "ServiceClass_Apply_Sub_${SubscriptionId}_$timestamp.csv"
 
$changes | Export-Csv -Path $outFile -NoTypeInformation
 
Write-Host "`nCombined log (RG + Resources): $outFile"

Write-Host "`nREAL APPLY COMPLETED — No prompts, all tags updated." -ForegroundColor Magenta

