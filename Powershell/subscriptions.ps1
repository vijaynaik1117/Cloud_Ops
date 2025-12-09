<#

REAL APPLY – MULTIPLE SUBSCRIPTIONS (SUB → RG → RESOURCES)
 
- For each subscription:

    * Read subscription-level ServiceClass tag.

    * PHASE 1: Update all Resource Groups' ServiceClass = subscription ServiceClass.

    * PHASE 2: Update all resources' ServiceClass = their RG's ServiceClass.
 
- Uses Set-AzResourceGroup (no -Force) and Set-AzResource (-Force).

- Outputs ONE combined CSV for all subscriptions and all scopes.
 
⚠ Really updates tags.

#>
 
param(

    # Optional: specific subscription IDs. If omitted, all visible subscriptions are processed.

    [string[]]$SubscriptionIds,
 
    # Output folder for the combined CSV

    [string]$OutputFolder = "C:\AzureReports"

)
 
# -------- Ensure Context --------

$ctx = Get-AzContext -ErrorAction SilentlyContinue

if (-not $ctx) { throw "Run Connect-AzAccount first." }
 
# -------- Resolve Subscriptions to Process --------

$subs = @()
 
if ($SubscriptionIds -and $SubscriptionIds.Count -gt 0) {

    foreach ($id in $SubscriptionIds) {

        try {

            $subs += Get-AzSubscription -SubscriptionId $id -ErrorAction Stop

        } catch {

            Write-Warning "Skipping subscription $id – unable to retrieve (check access)."

        }

    }

} else {

    $subs = Get-AzSubscription -ErrorAction Stop

}
 
if (-not $subs -or $subs.Count -eq 0) {

    throw "No subscriptions found to process."

}
 
# Ensure output folder

if (-not (Test-Path $OutputFolder)) {

    New-Item -ItemType Directory -Path $OutputFolder | Out-Null

}
 
$changes = @()   # Single combined log for all subs
 
foreach ($sub in $subs) {
 
    Write-Host "`n==========================================" -ForegroundColor DarkCyan

    Write-Host "Processing subscription: $($sub.Name) ($($sub.Id))" -ForegroundColor Cyan
 
    $subTags = $sub.Tags

    if (-not $subTags -or -not $subTags.ContainsKey("ServiceClass")) {

        Write-Warning "Skipping subscription $($sub.Id) – no ServiceClass tag at subscription level."

        continue

    }
 
    $subscriptionServiceClass = $subTags["ServiceClass"]

    Write-Host " Subscription ServiceClass = $subscriptionServiceClass" -ForegroundColor Yellow
 
    # Set context to this subscription

    Set-AzContext -SubscriptionId $sub.Id | Out-Null
 
    # =========================================================

    # PHASE 1 — APPLY TAG TO RESOURCE GROUPS

    # =========================================================

    Write-Host " PHASE 1: Updating Resource Groups..." -ForegroundColor Cyan
 
    try {

        $resourceGroups = Get-AzResourceGroup -ErrorAction Stop

    } catch {

        Write-Warning "  Failed to list RGs in subscription $($sub.Id). Skipping this subscription."

        continue

    }
 
    foreach ($rg in $resourceGroups) {
 
        $rgName    = $rg.ResourceGroupName

        $rgTags    = $rg.Tags

        $rgCurrent = $null
 
        if ($rgTags -and $rgTags.ContainsKey("ServiceClass")) {

            $rgCurrent = $rgTags["ServiceClass"]

        }
 
        $rgTarget = $subscriptionServiceClass
 
        # Already aligned -> skip

        if ($rgCurrent -eq $rgTarget) { continue }
 
        $rgAction = if ($null -eq $rgCurrent) { "Add" } else { "Update" }
 
        Write-Host "  [RG $rgAction] $rgName" -ForegroundColor Cyan
 
        # Merge tags

        $newRgTags = @{}

        if ($rgTags) { $rgTags.GetEnumerator() | ForEach-Object { $newRgTags[$_.Key] = $_.Value } }

        $newRgTags["ServiceClass"] = $rgTarget
 
        try {

            # Your Az version: no -Force here

            Set-AzResourceGroup -Name $rgName -Tag $newRgTags -ErrorAction Stop | Out-Null

            $result = "Success"

            $errMsg = ""

        } catch {

            $result = "Failed"

            $errMsg = $_.Exception.Message

            Write-Warning "   Failed to update RG ${rgName}: $errMsg"

        }
 
        $changes += [PSCustomObject]@{

            Scope                    = "ResourceGroup"

            SubscriptionId           = $sub.Id

            SubscriptionName         = $sub.Name

            SubscriptionServiceClass = $subscriptionServiceClass

            ResourceGroup            = $rgName

            RGServiceClassCurrent    = $rgCurrent

            RGServiceClassNew        = $rgTarget

            ResourceName             = $null

            ResourceType             = $null

            ResourceId               = "/subscriptions/$($sub.Id)/resourceGroups/$rgName"

            OldServiceClass          = $rgCurrent

            NewServiceClass          = $rgTarget

            

            

            Action                   = $rgAction

            Result                   = $result

            ErrorMessage             = $errMsg

        }

    }
 
    # =========================================================

    # PHASE 2 — APPLY TAG TO RESOURCES BASED ON RG TAG

    # =========================================================

    Write-Host " PHASE 2: Updating Resources..." -ForegroundColor Cyan
 
    # Refresh RGs after Phase 1

    try {

        $resourceGroupsAfter = Get-AzResourceGroup -ErrorAction Stop

    } catch {

        Write-Warning "  Failed to re-read RGs in subscription $($sub.Id). Skipping resource updates for this subscription."

        continue

    }
 
    foreach ($rg in $resourceGroupsAfter) {
 
        $rgName = $rg.ResourceGroupName

        $rgTags = $rg.Tags
 
        if (-not $rgTags -or -not $rgTags.ContainsKey("ServiceClass")) {

            Write-Warning "  RG ${rgName} missing ServiceClass after Phase 1. Skipping its resources."

            continue

        }
 
        $rgServiceClass = $rgTags["ServiceClass"]
 
        Write-Host "  RG: $rgName (ServiceClass = $rgServiceClass)" -ForegroundColor DarkGray
 
        try {

            $resources = Get-AzResource -ResourceGroupName $rgName -ErrorAction Stop

        } catch {

            Write-Warning "   Failed to list resources in RG ${rgName}. Skipping this RG."

            continue

        }
 
        foreach ($res in $resources) {
 
            $resTags      = $res.Tags

            $currentValue = $null
 
            if ($resTags -and $resTags.ContainsKey("ServiceClass")) {

                $currentValue = $resTags["ServiceClass"]

            }
 
            if ($currentValue -eq $rgServiceClass) { continue }
 
            $resAction = if ($null -eq $currentValue) { "Add" } else { "Update" }
 
            Write-Host "    [Res $resAction] $($res.Name)" -ForegroundColor Cyan
 
            # Merge tags

            $newResTags = @{}

            if ($resTags) { $resTags.GetEnumerator() | ForEach-Object { $newResTags[$_.Key] = $_.Value } }

            $newResTags["ServiceClass"] = $rgServiceClass
 
            try {

                Set-AzResource -ResourceId $res.ResourceId -Tag $newResTags -Force -ErrorAction Stop | Out-Null

                $result = "Success"

                $errMsg = ""

            } catch {

                $result = "Failed"

                $errMsg = $_.Exception.Message

                Write-Warning "     Failed to update $($res.ResourceId): $errMsg"

            }
 
            $changes += [PSCustomObject]@{

                Scope                    = "Resource"

                SubscriptionId           = $sub.Id

                SubscriptionName         = $sub.Name

                SubscriptionServiceClass = $subscriptionServiceClass

                ResourceGroup            = $rgName

                RGServiceClassCurrent    = $rgServiceClass

                RGServiceClassNew        = $rgServiceClass

                NewServiceClass          = $rgServiceClass

                ResourceName             = $res.Name

                ResourceType             = $res.ResourceType

                ResourceId               = $res.ResourceId

                OldServiceClass          = $currentValue

                

                

                

                Action                   = $resAction

                Result                   = $result

                ErrorMessage             = $errMsg

            }

        }

    }
 
    Write-Host " Completed subscription: $($sub.Name)" -ForegroundColor Green

}
 
# =========================================================

# EXPORT SINGLE CSV LOG (ALL SUBSCRIPTIONS)

# =========================================================

$timestamp = Get-Date -Format "yyyyMMdd_HHmmss"

$outFile   = Join-Path $OutputFolder "ServiceClass_Apply_AllSubs_$timestamp.csv"
 
$changes | Export-Csv -Path $outFile -NoTypeInformation
 
Write-Host "`nCombined log for all subscriptions (RG + Resources): $outFile"

Write-Host "`nREAL APPLY COMPLETED — No prompts, all tags updated." -ForegroundColor Magenta

 