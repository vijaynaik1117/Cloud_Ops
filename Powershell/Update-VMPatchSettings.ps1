# ============================================================
# Update-VMPatchSettings.ps1
# Reads vm_list.xlsx and sets PatchMode + AssessmentMode
# to "AutomaticByPlatform" for each Windows VM.
# ============================================================
# REQUIREMENTS:
#   - Az PowerShell module  (Install-Module Az -Force)
#   - ImportExcel module    (Install-Module ImportExcel -Force)
#   - vm_list.xlsx with columns: VMName | SubscriptionName | ResourceGroup
# ============================================================

param (
    [string]$ExcelPath = ".\vm_list.xlsx",
    [string]$LogPath   = ".\VM_PatchUpdate_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
)

# ---------- helpers --------------------------------------------------
function Write-Log {
    param([string]$Message, [string]$Level = "INFO")
    $ts   = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $line = "[$ts] [$Level] $Message"
    Write-Host $line -ForegroundColor $(
        switch ($Level) {
            "ERROR"   { "Red"    }
            "WARNING" { "Yellow" }
            "SUCCESS" { "Green"  }
            default   { "White"  }
        }
    )
    Add-Content -Path $LogPath -Value $line
}

# ---------- preflight ------------------------------------------------
if (-not (Get-Module -ListAvailable -Name ImportExcel)) {
    Write-Log "ImportExcel module not found. Run: Install-Module ImportExcel -Force" "ERROR"
    exit 1
}
if (-not (Test-Path $ExcelPath)) {
    Write-Log "Excel file not found: $ExcelPath" "ERROR"
    exit 1
}

Import-Module ImportExcel -ErrorAction Stop

# ---------- load VM list ---------------------------------------------
Write-Log "Loading VM list from: $ExcelPath"
$vmList = Import-Excel -Path $ExcelPath

# Validate required columns
$required = @("VMName", "SubscriptionName", "ResourceGroup")
foreach ($col in $required) {
    if ($vmList[0].PSObject.Properties.Name -notcontains $col) {
        Write-Log "Missing required column '$col' in Excel file." "ERROR"
        exit 1
    }
}

Write-Log "Found $($vmList.Count) VM(s) to process."

# ---------- track results --------------------------------------------
$results = @()
$currentSub = $null

# ---------- process each VM ------------------------------------------
foreach ($row in $vmList) {
    $vmName        = $row.VMName.Trim()
    $subscripName  = $row.SubscriptionName.Trim()
    $resourceGroup = $row.ResourceGroup.Trim()

    Write-Log "Processing: $vmName | RG: $resourceGroup | Sub: $subscripName"

    # Switch subscription only when it changes (saves time)
    if ($subscripName -ne $currentSub) {
        try {
            Set-AzContext -SubscriptionName $subscripName -ErrorAction Stop | Out-Null
            $currentSub = $subscripName
            Write-Log "Switched to subscription: $subscripName"
        }
        catch {
            Write-Log "Failed to switch to subscription '$subscripName': $_" "ERROR"
            $results += [PSCustomObject]@{
                VMName           = $vmName
                SubscriptionName = $subscripName
                ResourceGroup    = $resourceGroup
                Status           = "FAILED"
                Reason           = "Subscription switch failed: $_"
            }
            continue
        }
    }

    # Get VM object
    try {
        $vm = Get-AzVM -ResourceGroupName $resourceGroup -Name $vmName -ErrorAction Stop
    }
    catch {
        Write-Log "VM not found – $vmName in $resourceGroup : $_" "ERROR"
        $results += [PSCustomObject]@{
            VMName           = $vmName
            SubscriptionName = $subscripName
            ResourceGroup    = $resourceGroup
            Status           = "FAILED"
            Reason           = "VM not found: $_"
        }
        continue
    }

    # Validate it is a Windows VM
    if ($null -eq $vm.OSProfile.WindowsConfiguration) {
        Write-Log "$vmName is not a Windows VM – skipping." "WARNING"
        $results += [PSCustomObject]@{
            VMName           = $vmName
            SubscriptionName = $subscripName
            ResourceGroup    = $resourceGroup
            Status           = "SKIPPED"
            Reason           = "Not a Windows VM"
        }
        continue
    }

    # Apply patch settings
    try {
        $vm.OSProfile.WindowsConfiguration.PatchSettings.PatchMode      = "AutomaticByPlatform"
        $vm.OSProfile.WindowsConfiguration.PatchSettings.AssessmentMode = "AutomaticByPlatform"

        Update-AzVM -ResourceGroupName $resourceGroup -VM $vm -ErrorAction Stop | Out-Null

        Write-Log "SUCCESS – $vmName updated." "SUCCESS"
        $results += [PSCustomObject]@{
            VMName           = $vmName
            SubscriptionName = $subscripName
            ResourceGroup    = $resourceGroup
            Status           = "SUCCESS"
            Reason           = ""
        }
    }
    catch {
        Write-Log "Update failed for $vmName : $_" "ERROR"
        $results += [PSCustomObject]@{
            VMName           = $vmName
            SubscriptionName = $subscripName
            ResourceGroup    = $resourceGroup
            Status           = "FAILED"
            Reason           = "$_"
        }
    }
}

# ---------- summary --------------------------------------------------
$success = ($results | Where-Object Status -eq "SUCCESS").Count
$failed  = ($results | Where-Object Status -eq "FAILED").Count
$skipped = ($results | Where-Object Status -eq "SKIPPED").Count

Write-Log "=========================================="
Write-Log "Done. Total: $($vmList.Count) | Success: $success | Failed: $failed | Skipped: $skipped"
Write-Log "Log saved to: $LogPath"

# Export results to CSV next to the log
$csvPath = $LogPath -replace "\.log$", "_Results.csv"
$results | Export-Csv -Path $csvPath -NoTypeInformation
Write-Log "Results CSV: $csvPath"
