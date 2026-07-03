#Requires -Modules Az.Accounts, Az.Compute, ImportExcel

<#
.SYNOPSIS
    Bulk update Azure VM Patch Orchestration Mode to AutomaticByPlatform
    for Azure Update Manager compatibility.

.DESCRIPTION
    Reads vm_list.xlsx with columns: VMName, SubscriptionName, ResourceGroup
    Sets PatchMode and AssessmentMode = AutomaticByPlatform on each VM.
    Outputs a result report to patch_results.xlsx.

.PARAMETER ExcelPath
    Path to the input Excel file. Default: .\vm_list.xlsx

.PARAMETER ResultPath
    Path to save the results Excel file. Default: .\patch_results.xlsx

.PARAMETER WhatIf
    Dry run — shows what would be changed without making any changes.

.EXAMPLE
    # Dry run first (recommended)
    .\Update-PatchMode-Bulk.ps1 -WhatIf

    # Run for real
    .\Update-PatchMode-Bulk.ps1

    # Custom file path
    .\Update-PatchMode-Bulk.ps1 -ExcelPath "C:\vm_list.xlsx"
#>

[CmdletBinding(SupportsShouldProcess)]
param (
    [string]$ExcelPath  = ".\vm_list.xlsx",
    [string]$ResultPath = ".\patch_results.xlsx"
)

# ─────────────────────────────────────────────
# FUNCTIONS
# ─────────────────────────────────────────────

function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $color = switch ($Level) {
        "SUCCESS" { "Green"  }
        "WARNING" { "Yellow" }
        "ERROR"   { "Red"    }
        "SKIP"    { "Cyan"   }
        default   { "White"  }
    }
    Write-Host "[$timestamp] [$Level] $Message" -ForegroundColor $color
}

function Install-RequiredModules {
    $modules = @("Az.Accounts", "Az.Compute", "ImportExcel")
    foreach ($mod in $modules) {
        if (-not (Get-Module -ListAvailable -Name $mod)) {
            Write-Log "Installing missing module: $mod" "WARNING"
            Install-Module -Name $mod -Scope CurrentUser -Force -AllowClobber
        }
    }
    Import-Module ImportExcel -ErrorAction Stop
}

function Get-VMPatchStatus {
    param($VM)
    $os = $VM.StorageProfile.OsDisk.OsType
    if ($os -eq "Windows") {
        return @{
            OsType         = "Windows"
            PatchMode      = $VM.OSProfile.WindowsConfiguration.PatchSettings.PatchMode
            AssessmentMode = $VM.OSProfile.WindowsConfiguration.PatchSettings.AssessmentMode
        }
    } else {
        return @{
            OsType         = "Linux"
            PatchMode      = $VM.OSProfile.LinuxConfiguration.PatchSettings.PatchMode
            AssessmentMode = $VM.OSProfile.LinuxConfiguration.PatchSettings.AssessmentMode
        }
    }
}

# ─────────────────────────────────────────────
# MAIN
# ─────────────────────────────────────────────

Write-Log "===== Azure Update Manager - Bulk Patch Mode Updater =====" "INFO"
Write-Log "Script started by: $env:USERNAME on $env:COMPUTERNAME"

# 1. Check modules
Install-RequiredModules

# 2. Validate Excel file
if (-not (Test-Path $ExcelPath)) {
    Write-Log "Excel file not found: $ExcelPath" "ERROR"
    exit 1
}

# 3. Load VM list
Write-Log "Loading VM list from: $ExcelPath"
$vmList = Import-Excel -Path $ExcelPath

# Validate required columns
$requiredCols = @("VMName", "SubscriptionName", "ResourceGroup")
$actualCols   = ($vmList | Get-Member -MemberType NoteProperty).Name
foreach ($col in $requiredCols) {
    if ($col -notin $actualCols) {
        Write-Log "Missing required column: '$col'. Found: $($actualCols -join ', ')" "ERROR"
        exit 1
    }
}

Write-Log "Loaded $($vmList.Count) VM(s) from Excel."

# 4. Ensure logged in to Azure
try {
    $context = Get-AzContext
    if (-not $context) { throw }
    Write-Log "Already logged in as: $($context.Account.Id)"
} catch {
    Write-Log "Not logged in. Running Connect-AzAccount..." "WARNING"
    Connect-AzAccount
}

# 5. Cache all subscriptions once
Write-Log "Fetching available subscriptions..."
$subscriptions = Get-AzSubscription | Select-Object Name, Id
$subMap = @{}
foreach ($sub in $subscriptions) { $subMap[$sub.Name] = $sub.Id }

# 6. Process each VM
$results        = [System.Collections.Generic.List[PSObject]]::new()
$currentSubId   = $null

foreach ($row in $vmList) {
    $vmName  = $row.VMName.Trim()
    $subName = $row.SubscriptionName.Trim()
    $rg      = $row.ResourceGroup.Trim()

    Write-Log "─────────────────────────────────────────" "INFO"
    Write-Log "Processing: $vmName | Sub: $subName | RG: $rg"

    $result = [PSCustomObject]@{
        VMName           = $vmName
        SubscriptionName = $subName
        ResourceGroup    = $rg
        OsType           = "-"
        PreviousPatchMode      = "-"
        PreviousAssessmentMode = "-"
        NewPatchMode           = "-"
        NewAssessmentMode      = "-"
        Status           = "-"
        Detail           = "-"
        Timestamp        = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    }

    # Resolve subscription
    $subId = $subMap[$subName]
    if (-not $subId) {
        Write-Log "Subscription '$subName' not found or no access." "SKIP"
        $result.Status = "SKIPPED"
        $result.Detail = "Subscription not found or no access"
        $results.Add($result)
        continue
    }

    # Switch subscription context only if needed
    if ($currentSubId -ne $subId) {
        Write-Log "Switching to subscription: $subName ($subId)"
        Set-AzContext -SubscriptionId $subId | Out-Null
        $currentSubId = $subId
    }

    try {
        # Get VM
        $vm = Get-AzVM -ResourceGroupName $rg -Name $vmName -ErrorAction Stop

        # Read current patch settings
        $before = Get-VMPatchStatus -VM $vm
        $result.OsType                 = $before.OsType
        $result.PreviousPatchMode      = $before.PatchMode
        $result.PreviousAssessmentMode = $before.AssessmentMode

        Write-Log "OS: $($before.OsType) | Current PatchMode: $($before.PatchMode) | AssessmentMode: $($before.AssessmentMode)"

        # Skip if already correct
        if ($before.PatchMode -eq "AutomaticByPlatform" -and $before.AssessmentMode -eq "AutomaticByPlatform") {
            Write-Log "Already set to AutomaticByPlatform. Skipping." "SUCCESS"
            $result.Status            = "ALREADY_CORRECT"
            $result.NewPatchMode      = "AutomaticByPlatform"
            $result.NewAssessmentMode = "AutomaticByPlatform"
            $result.Detail            = "No change needed"
            $results.Add($result)
            continue
        }

        # Apply changes
        if ($PSCmdlet.ShouldProcess("$vmName in $rg", "Set PatchMode=AutomaticByPlatform, AssessmentMode=AutomaticByPlatform")) {
            if ($before.OsType -eq "Windows") {
                $vm.OSProfile.WindowsConfiguration.PatchSettings.PatchMode      = "AutomaticByPlatform"
                $vm.OSProfile.WindowsConfiguration.PatchSettings.AssessmentMode = "AutomaticByPlatform"
            } else {
                $vm.OSProfile.LinuxConfiguration.PatchSettings.PatchMode        = "AutomaticByPlatform"
                $vm.OSProfile.LinuxConfiguration.PatchSettings.AssessmentMode   = "AutomaticByPlatform"
            }

            Write-Log "Applying update to $vmName ..."
            Update-AzVM -ResourceGroupName $rg -VM $vm -ErrorAction Stop | Out-Null

            $result.Status            = "SUCCESS"
            $result.NewPatchMode      = "AutomaticByPlatform"
            $result.NewAssessmentMode = "AutomaticByPlatform"
            $result.Detail            = "Updated successfully"
            Write-Log "Successfully updated: $vmName" "SUCCESS"
        } else {
            # WhatIf mode
            $result.Status = "WHATIF"
            $result.Detail = "WhatIf: Would set AutomaticByPlatform"
            Write-Log "[WHATIF] Would update $vmName" "WARNING"
        }

    } catch {
        $errMsg = $_.Exception.Message
        Write-Log "FAILED on ${vmName}: $errMsg" "ERROR"
        $result.Status = "FAILED"
        $result.Detail = $errMsg
    }

    $results.Add($result)
    Start-Sleep -Seconds 1  # Avoid API throttling
}

# ─────────────────────────────────────────────
# 7. Export results to Excel
# ─────────────────────────────────────────────
Write-Log "─────────────────────────────────────────"
Write-Log "Exporting results to: $ResultPath"

$results | Export-Excel -Path $ResultPath -WorksheetName "Results" -AutoSize -BoldTopRow -FreezeTopRow `
    -ConditionalText (
        New-ConditionalText "SUCCESS"         -ConditionalTextColor White -BackgroundColor Green,
        New-ConditionalText "ALREADY_CORRECT" -ConditionalTextColor Black -BackgroundColor LightGreen,
        New-ConditionalText "FAILED"          -ConditionalTextColor White -BackgroundColor Red,
        New-ConditionalText "SKIPPED"         -ConditionalTextColor Black -BackgroundColor Orange,
        New-ConditionalText "WHATIF"          -ConditionalTextColor Black -BackgroundColor Yellow
    )

# ─────────────────────────────────────────────
# 8. Summary
# ─────────────────────────────────────────────
$total   = $results.Count
$success = ($results | Where-Object Status -eq "SUCCESS").Count
$already = ($results | Where-Object Status -eq "ALREADY_CORRECT").Count
$failed  = ($results | Where-Object Status -eq "FAILED").Count
$skipped = ($results | Where-Object Status -in @("SKIPPED","WHATIF")).Count

Write-Log "═════════════════════════════════════════"
Write-Log "SUMMARY"
Write-Log "═════════════════════════════════════════"
Write-Log "Total VMs   : $total"
Write-Log "Updated     : $success"  "SUCCESS"
Write-Log "Already OK  : $already"  "SUCCESS"
Write-Log "Failed      : $failed"   $(if ($failed  -gt 0) {"ERROR"}   else {"INFO"})
Write-Log "Skipped     : $skipped"  $(if ($skipped -gt 0) {"WARNING"} else {"INFO"})
Write-Log "Results saved to: $ResultPath"
Write-Log "Script completed."
