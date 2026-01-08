<#
REAL VERSION – TAGS ARE MODIFIED

- Reads subscriptions from Excel (column: SubscriptionId)
- For each subscription:
  - Reads ServiceClass from subscription tag
  - PHASE 1: Apply ServiceClass to all RGs (add/update)
  - PHASE 2: Apply ServiceClass to all resources in each RG (add/update, via Update-AzTag -Merge)
- Writes a combined CSV report INCREMENTALLY as it runs
- Resume-friendly: re-runs do not duplicate report rows (idempotent tagging is safe)
#>

# =====================================================================
# FIXED CONFIGURATION (EDIT THESE PATHS)
# =====================================================================

# Excel with a column "SubscriptionId"
$SubscriptionListPath = "C:\Scripts\Input_Files\Subscriptionlist.xlsx"   # <-- CHANGE THIS

# Folder where report will be written
$OutputFolder    = "C:\Scripts\Output_Files"          # <-- CHANGE IF NEEDED
$OutputFileName  = "ServiceClass_Real_AllSubscriptions1.csv"

# =====================================================================
# INITIAL SETUP
# =====================================================================

# Ensure Az context is available
$ctx = Get-AzContext -ErrorAction SilentlyContinue
if (-not $ctx) { throw "Run Connect-AzAccount first." }

# Ensure ImportExcel module is available (for Import-Excel)
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    throw "ImportExcel module is required. Install via: Install-Module ImportExcel -Scope CurrentUser"
}

if (-not (Test-Path $SubscriptionListPath)) {
    throw "Subscription Excel file not found at: $SubscriptionListPath"
}

# Ensure output folder exists
if (-not (Test-Path $OutputFolder)) {
    New-Item -ItemType Directory -Path $OutputFolder | Out-Null
}

$outFile = Join-Path $OutputFolder $OutputFileName

# For tracking + resume
$script:changes       = @()
$script:processedKeys = New-Object 'System.Collections.Generic.HashSet[string]'
$script:fileInitialised = $false

# =====================================================================
# LOAD SUBSCRIPTIONS FROM EXCEL
# =====================================================================

try {
    # Assumes Sheet1 and column "SubscriptionId"
    $subTable = Import-Excel -Path $SubscriptionListPath -WorksheetName "Sheet1" -ErrorAction Stop
} catch {
    throw "Failed to read Excel file. Ensure it has Sheet1. Error: $($_.Exception.Message)"
}

if (-not $subTable -or $subTable.Count -eq 0) {
    throw "No rows found in Excel file: $SubscriptionListPath"
}

if (-not ($subTable[0].PSObject.Properties.Name -contains "SubscriptionId")) {
    throw "Expected a column named 'SubscriptionId' in the Excel file."
}

$SubscriptionIdsFromFile = $subTable |
    Select-Object -ExpandProperty SubscriptionId |
    Where-Object { $_ -and $_.ToString().Trim() -ne "" } |
    Select-Object -Unique

if (-not $SubscriptionIdsFromFile -or $SubscriptionIdsFromFile.Count -eq 0) {
    throw "No valid entries found in 'SubscriptionId' column."
}

# =====================================================================
# RESUME SUPPORT – LOAD EXISTING REPORT (IF ANY)
# =====================================================================

if (Test-Path $outFile) {
    Write-Host "Existing report found. Loading for resume: $outFile" -ForegroundColor Yellow

    try {
        $existing = Import-Csv -Path $outFile -ErrorAction Stop
        foreach ($row in $existing) {
            $script:changes += $row
            $key = "{0}|{1}|{2}|{3}" -f $row.Scope, $row.SubscriptionId, $row.ResourceGroup, $row.ResourceId
            [void]$script:processedKeys.Add($key)
        }

        if ($existing.Count -gt 0) {
            $script:fileInitialised = $true
        }
    } catch {
        Write-Warning ("Failed to read existing report file. Resume may not work as expected. Error: {0}" -f $_.Exception.Message)
    }
}

# =====================================================================
# HELPER: WRITE CHANGE ROW (PARALLEL + NO DUPLICATES)
# =====================================================================

function Write-ChangeRow {
    param(
        [Parameter(Mandatory = $true)]
        [pscustomobject]$Row
    )

    $key = "{0}|{1}|{2}|{3}" -f $Row.Scope, $Row.SubscriptionId, $Row.ResourceGroup, $Row.ResourceId

    if ($script:processedKeys.Contains($key)) {
        # Already logged in a previous run – skip logging
        return
    }

    $script:changes += $Row
    [void]$script:processedKeys.Add($key)

    if (-not $script:fileInitialised) {
        $Row | Export-Csv -Path $outFile -NoTypeInformation
        $script:fileInitialised = $true
    } else {
        $Row | Export-Csv -Path $outFile -NoTypeInformation -Append
    }
}

# =====================================================================
# RESOLVE SUBSCRIPTIONS (BY ID OR NAME)
# =====================================================================

$subs = @()

foreach ($subIdRaw in $SubscriptionIdsFromFile) {
    $idTrim = $subIdRaw.ToString().Trim()
    if (-not $idTrim) { continue }

    $resolvedSub = $null

    # Try as SubscriptionId
    try {
        $resolvedSub = Get-AzSubscription -SubscriptionId $idTrim -ErrorAction Stop
    } catch { }

    # If not found, try as SubscriptionName
    if (-not $resolvedSub) {
        try {
            $resolvedSub = Get-AzSubscription -SubscriptionName $idTrim -ErrorAction Stop
        } catch { }
    }

    if ($resolvedSub) {
        $subs += $resolvedSub
    } else {
        Write-Warning ("Skipping '{0}' from Excel – could not resolve as SubscriptionId or SubscriptionName." -f $idTrim)
    }
}

if (-not $subs -or $subs.Count -eq 0) {
    throw "Could not resolve any subscriptions from the Excel file."
}

$subs = $subs | Sort-Object -Property Id -Unique

# =====================================================================
# MAIN – REAL TAG APPLY (PHASE 1 + PHASE 2)
# =====================================================================

foreach ($sub in $subs) {

    Write-Host "`n======================================================" -ForegroundColor DarkCyan
    Write-Host ("REAL APPLY - Subscription: {0} ({1})" -f $sub.Name, $sub.Id) -ForegroundColor Cyan

    $subTags = $sub.Tags
    if (-not $subTags -or -not $subTags.ContainsKey("ServiceClass")) {
        Write-Warning ("Skipping subscription {0} — missing ServiceClass tag at subscription level." -f $sub.Id)
        continue
    }

    $subscriptionServiceClass = $subTags["ServiceClass"]
    Write-Host " Subscription ServiceClass: $subscriptionServiceClass" -ForegroundColor Yellow

    # Set context
    Set-AzContext -SubscriptionId $sub.Id | Out-Null

    # ---------------------------------------------------------------
    # PHASE 1 – APPLY TO RESOURCE GROUPS
    # ---------------------------------------------------------------

    Write-Host " PHASE 1: Tagging Resource Groups..." -ForegroundColor Cyan

    try {
        $resourceGroups = Get-AzResourceGroup -ErrorAction Stop
    } catch {
        Write-Warning (" Failed to list RGs in subscription {0}: {1}" -f $sub.Id, $_.Exception.Message)
        continue
    }

    foreach ($rg in $resourceGroups) {

        $rgName = $rg.ResourceGroupName
        $rgTags = $rg.Tags
        $rgCurrent = $null

        if ($rgTags -and $rgTags.ContainsKey("ServiceClass")) {
            $rgCurrent = $rgTags["ServiceClass"]
        }

        $rgTarget = $subscriptionServiceClass

        # Already aligned – nothing to do
        if ($rgCurrent -eq $rgTarget) { continue }

        $rgAction = if ($null -eq $rgCurrent) { "Add" } else { "Update" }

        Write-Host "  [RG $rgAction] $rgName → ServiceClass = '$rgTarget'" -ForegroundColor Cyan

        $result      = "Success"
        $errorText   = ""

        try {
            # Prepare tag hashtable (preserve existing tags)
            $newTags = @{}
            if ($rgTags) {
                $newTags = @{} + $rgTags
            }
            $newTags["ServiceClass"] = $rgTarget

            Set-AzResourceGroup -Name $rgName -Tag $newTags -ErrorAction Stop | Out-Null
        } catch {
            $result    = "Failed"
            $errorText = $_.Exception.Message
            Write-Warning ("   Failed to tag RG {0}: {1}" -f $rgName, $errorText)
        }

        $row = [PSCustomObject]@{
            Scope                    = "ResourceGroup"
            SubscriptionId           = $sub.Id
            SubscriptionName         = $sub.Name
            ResourceGroup            = $rgName
            ResourceName             = ""
            ResourceType             = ""
            ResourceId               = "/subscriptions/$($sub.Id)/resourceGroups/$rgName"
            OldServiceClass          = $rgCurrent
            NewServiceClass          = $rgTarget
            RGServiceClassCurrent    = $rgCurrent
            RGServiceClassNew        = $rgTarget
            SubscriptionServiceClass = $subscriptionServiceClass
            Action                   = $rgAction
            Result                   = $result
            ErrorMessage             = $errorText
        }

        Write-ChangeRow -Row $row
    }

    # ---------------------------------------------------------------
    # PHASE 2 – APPLY TO RESOURCES
    # ---------------------------------------------------------------

    Write-Host " PHASE 2: Tagging Resources..." -ForegroundColor Cyan

    try {
        $resourceGroupsAfter = Get-AzResourceGroup -ErrorAction Stop
    } catch {
        Write-Warning (" Failed to re-read RGs in subscription {0}: {1}" -f $sub.Id, $_.Exception.Message)
        continue
    }

    foreach ($rg in $resourceGroupsAfter) {

        $rgName = $rg.ResourceGroupName
        $rgTags = $rg.Tags

        # After Phase 1, RG ServiceClass should be aligned to subscription
        $rgServiceClass = $subscriptionServiceClass

        Write-Host "  RG: $rgName (Target RG ServiceClass = $rgServiceClass)" -ForegroundColor DarkGray

        try {
            $resources = Get-AzResource -ResourceGroupName $rgName -ErrorAction Stop
        } catch {
            Write-Warning ("   Failed to list resources in RG {0}: {1}" -f $rgName, $_.Exception.Message)
            continue
        }

        foreach ($res in $resources) {

            $resTags      = $res.Tags
            $currentValue = $null

            if ($resTags -and $resTags.ContainsKey("ServiceClass")) {
                $currentValue = $resTags["ServiceClass"]
            }

            # No change needed
            if ($currentValue -eq $rgServiceClass) { continue }

            $resAction = if ($null -eq $currentValue) { "Add" } else { "Update" }

            Write-Host "    [Res $resAction] $($res.Name) → ServiceClass = '$rgServiceClass'" -ForegroundColor Cyan

            $resResult    = "Success"
            $resErrorText = ""

            try {
                # Use Update-AzTag to merge ServiceClass tag, preserving others
                Update-AzTag -ResourceId $res.ResourceId -Tag @{ ServiceClass = $rgServiceClass } -Operation Merge -ErrorAction Stop | Out-Null
            } catch {
                $resResult    = "Failed"
                $resErrorText = $_.Exception.Message
                Write-Warning ("     Failed to tag resource {0}: {1}" -f $res.Name, $resErrorText)
            }

            $row = [PSCustomObject]@{
                Scope                    = "Resource"
                SubscriptionId           = $sub.Id
                SubscriptionName         = $sub.Name
                ResourceGroup            = $rgName
                ResourceName             = $res.Name
                ResourceType             = $res.ResourceType
                ResourceId               = $res.ResourceId
                OldServiceClass          = $currentValue
                NewServiceClass          = $rgServiceClass
                RGServiceClassCurrent    = $rgServiceClass
                RGServiceClassNew        = $rgServiceClass
                SubscriptionServiceClass = $subscriptionServiceClass
                Action                   = $resAction
                Result                   = $resResult
                ErrorMessage             = $resErrorText
            }

            Write-ChangeRow -Row $row
        }
    }

    Write-Host " REAL APPLY completed for subscription: $($sub.Name)" -ForegroundColor Green
}

# =====================================================================
# FINAL
# =====================================================================

Write-Host "`nREAL APPLY report (RG + Resources) written to: $outFile" -ForegroundColor Cyan
Write-Host "Tags have been modified according to subscription ServiceClass." -ForegroundColor Magenta
Write-Host "You can re-run the script; it won't duplicate rows in the CSV." -ForegroundColor DarkCyan
