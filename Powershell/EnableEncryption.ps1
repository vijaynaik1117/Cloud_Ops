# =============================================================================
# Enable-EncryptionAtHost.ps1
# -----------------------------------------------------------------------------
# Purpose  : Reads encryption_at_host_audit.csv, filters VMs where
#            EncryptionAtHost = Disabled, then for each VM:
#              1. Stops (deallocates) the VM
#              2. Enables Encryption At Host via Additional Settings
#              3. Starts the VM back up
# Usage    : .\Enable-EncryptionAtHost.ps1 -CsvPath "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\encryption_at_host_audit.csv"
# Author   : Azure Automation Script
# =============================================================================

[CmdletBinding(SupportsShouldProcess)]
param (
    [Parameter(Mandatory = $true)]
    [string]$CsvPath,

    [Parameter(Mandatory = $false)]
    [string]$LogPath = ".\EncryptionAtHost_Remediation_$(Get-Date -Format 'yyyyMMdd_HHmmss').log"
)

# -----------------------------------------------------------------------------
# Helper: Write structured log entries to console + log file
# -----------------------------------------------------------------------------
function Write-Log {
    param (
        [string]$Message,
        [ValidateSet("INFO","SUCCESS","WARNING","ERROR")]
        [string]$Level = "INFO"
    )
    $timestamp = Get-Date -Format "yyyy-MM-dd HH:mm:ss"
    $entry     = "[$timestamp] [$Level] $Message"

    switch ($Level) {
        "SUCCESS" { Write-Host $entry -ForegroundColor Green  }
        "WARNING" { Write-Host $entry -ForegroundColor Yellow }
        "ERROR"   { Write-Host $entry -ForegroundColor Red    }
        default   { Write-Host $entry -ForegroundColor Cyan   }
    }

    Add-Content -Path $LogPath -Value $entry
}

# -----------------------------------------------------------------------------
# 0. Pre-flight checks
# -----------------------------------------------------------------------------
Write-Log "============================================================="
Write-Log " Encryption-At-Host Remediation Script Starting"
Write-Log "============================================================="
Write-Log "CSV Path : $CsvPath"
Write-Log "Log File : $LogPath"

# Verify Az module
if (-not (Get-Module -ListAvailable -Name Az.Compute)) {
    Write-Log "Az.Compute module not found. Install with: Install-Module Az -Scope CurrentUser" "ERROR"
    exit 1
}

# Verify CSV exists
if (-not (Test-Path $CsvPath)) {
    Write-Log "CSV file not found at path: $CsvPath" "ERROR"
    exit 1
}

# -----------------------------------------------------------------------------
# 1. Login check – prompt if not already connected
# -----------------------------------------------------------------------------
try {
    $context = Get-AzContext -ErrorAction Stop
    if (-not $context) {
        Write-Log "No active Azure session found. Initiating login..." "WARNING"
        Connect-AzAccount -ErrorAction Stop
    } else {
        Write-Log "Already logged in as: $($context.Account.Id)"
    }
} catch {
    Write-Log "Azure login failed: $_" "ERROR"
    exit 1
}

# -----------------------------------------------------------------------------
# 2. Read & validate CSV
# -----------------------------------------------------------------------------
Write-Log "Reading CSV: $CsvPath"
$allVMs = Import-Csv -Path $CsvPath

# Validate required columns
$requiredCols = @("VMName","Subscription","ResourceGroup","EncryptionAtHost")
$csvCols      = $allVMs[0].PSObject.Properties.Name
foreach ($col in $requiredCols) {
    if ($col -notin $csvCols) {
        Write-Log "Missing required column '$col' in CSV." "ERROR"
        exit 1
    }
}

# Filter only Disabled VMs
$disabledVMs = $allVMs | Where-Object { $_.EncryptionAtHost.Trim() -eq "Disabled" }

Write-Log "Total VMs in CSV   : $($allVMs.Count)"
Write-Log "VMs with Disabled  : $($disabledVMs.Count)"

if ($disabledVMs.Count -eq 0) {
    Write-Log "No VMs found with EncryptionAtHost = Disabled. Nothing to do." "SUCCESS"
    exit 0
}

# Print the target list
Write-Log "-------------------------------------------------------------"
Write-Log "Target VMs to remediate:"
foreach ($vm in $disabledVMs) {
    Write-Log "  -> VMName: $($vm.VMName) | Subscription: $($vm.Subscription) | ResourceGroup: $($vm.ResourceGroup)"
}
Write-Log "-------------------------------------------------------------"

# -----------------------------------------------------------------------------
# 3. Remediation loop
# -----------------------------------------------------------------------------
$results = @()

foreach ($vm in $disabledVMs) {

    $vmName   = $vm.VMName.Trim()
    $subName  = $vm.Subscription.Trim()
    $rgName   = $vm.ResourceGroup.Trim()
    $status   = "UNKNOWN"
    $remark   = ""

    Write-Log "============================================================="
    Write-Log "Processing VM: $vmName | Sub: $subName | RG: $rgName"

    try {
        # ------------------------------------------------------------------
        # 3a. Switch to the correct subscription
        # ------------------------------------------------------------------
        Write-Log "Switching to subscription: $subName"
        $sub = Get-AzSubscription -SubscriptionName $subName -ErrorAction Stop
        Set-AzContext -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null
        Write-Log "Subscription context set: $($sub.Id)"

        # ------------------------------------------------------------------
        # 3b. Get VM object & verify it exists
        # ------------------------------------------------------------------
        Write-Log "Fetching VM object for: $vmName"
        $vmObj = Get-AzVM -ResourceGroupName $rgName -Name $vmName -ErrorAction Stop

        # Confirm current encryption state
        $currentState = $vmObj.SecurityProfile.EncryptionAtHost
        Write-Log "Current EncryptionAtHost setting on VM object: $currentState"

        # ------------------------------------------------------------------
        # 3c. STOP (Deallocate) the VM — required before changing this setting
        # ------------------------------------------------------------------
        Write-Log "Stopping (deallocating) VM: $vmName ..."
        Stop-AzVM -ResourceGroupName $rgName -Name $vmName -Force -ErrorAction Stop | Out-Null
        Write-Log "VM stopped successfully: $vmName" "SUCCESS"

        # Confirm deallocated
        $vmStatus = (Get-AzVM -ResourceGroupName $rgName -Name $vmName -Status).Statuses |
                     Where-Object { $_.Code -like "PowerState/*" }
        Write-Log "VM Power State: $($vmStatus.DisplayStatus)"

        # ------------------------------------------------------------------
        # 3d. Enable Encryption At Host (Additional Settings > Yes)
        # ------------------------------------------------------------------
        Write-Log "Enabling Encryption At Host on VM: $vmName ..."

        # Set the SecurityProfile flag
        $vmObj.SecurityProfile = [Microsoft.Azure.Management.Compute.Models.SecurityProfile]::new()
        $vmObj.SecurityProfile.EncryptionAtHost = $true

        # Apply the update
        Update-AzVM -ResourceGroupName $rgName -VM $vmObj -ErrorAction Stop | Out-Null
        Write-Log "Encryption At Host ENABLED successfully on: $vmName" "SUCCESS"

        # ------------------------------------------------------------------
        # 3e. START the VM
        # ------------------------------------------------------------------
        Write-Log "Starting VM: $vmName ..."
        Start-AzVM -ResourceGroupName $rgName -Name $vmName -ErrorAction Stop | Out-Null
        Write-Log "VM started successfully: $vmName" "SUCCESS"

        # Final verification
        $verifyVM    = Get-AzVM -ResourceGroupName $rgName -Name $vmName
        $finalStatus = $verifyVM.SecurityProfile.EncryptionAtHost
        Write-Log "VERIFICATION — EncryptionAtHost on $vmName : $finalStatus"

        $status = "SUCCESS"
        $remark = "EncryptionAtHost enabled. VM running."

    } catch {
        $status = "FAILED"
        $remark = $_.Exception.Message
        Write-Log "ERROR processing VM '$vmName': $remark" "ERROR"
    }

    # Collect result row
    $results += [PSCustomObject]@{
        VMName           = $vmName
        Subscription     = $subName
        ResourceGroup    = $rgName
        Status           = $status
        Remark           = $remark
        Timestamp        = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
    }
}

# -----------------------------------------------------------------------------
# 4. Export remediation summary report
# -----------------------------------------------------------------------------
$reportPath = ".\EncryptionAtHost_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
$results | Export-Csv -Path $reportPath -NoTypeInformation
Write-Log "============================================================="
Write-Log "REMEDIATION COMPLETE"
Write-Log "Summary Report saved to: $reportPath"
Write-Log "Log File saved to      : $LogPath"
Write-Log "============================================================="

# Print summary table to console
Write-Log "--- Final Summary ---"
foreach ($r in $results) {
    $lvl = if ($r.Status -eq "SUCCESS") { "SUCCESS" } else { "ERROR" }
    Write-Log "  $($r.VMName) [$($r.Subscription)] => $($r.Status) | $($r.Remark)" $lvl
}