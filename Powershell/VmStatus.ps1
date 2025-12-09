<#
.SYNOPSIS
    This script reads a list of Azure VMs from an Excel file (vm_list.xlsx)
    and checks if each VM is available and its current power status.
    
.REQUIREMENTS
    - Az PowerShell module
    - ImportExcel module
    - Valid Azure login session (Connect-AzAccount)
#>

# -------------------------
# Prerequisites
# -------------------------
Import-Module Az.Accounts -ErrorAction SilentlyContinue
Import-Module Az.Compute -ErrorAction SilentlyContinue
Import-Module ImportExcel -ErrorAction SilentlyContinue

# Login to Azure if not already
if (-not (Get-AzContext)) {
    Connect-AzAccount
}

# -------------------------
# Input and Output Paths
# -------------------------
$inputFile  = "C:\Users\NaikVija\Scripts\vm_list.xlsx"        # <-- Change this path
$outputFile = "C:\Users\NaikVija\Scripts\VM_Status_Report.xlsx"

# -------------------------
# Import VM List
# -------------------------
try {
    $vmList = Import-Excel -Path $inputFile
} catch {
    Write-Host "❌ Failed to read $inputFile. Ensure it's a valid .xlsx file." -ForegroundColor Red
    exit
}

if (-not $vmList) {
    Write-Host "⚠️ No data found in $inputFile" -ForegroundColor Yellow
    exit
}

# -------------------------
# Process Each VM
# -------------------------
$results = @()

foreach ($vm in $vmList) {
    $vmName        = $vm.VMName
    $subscription  = $vm.SubscriptionId
    $rgName        = $vm.ResourceGroup

    Write-Host "🔍 Checking VM: $vmName in Subscription: $subscription ..." -ForegroundColor Cyan

    try {
        # Switch to the right subscription
        Set-AzContext -SubscriptionId $subscription -ErrorAction Stop | Out-Null

        # Fetch VM status
        $vmInfo = Get-AzVM -Name $vmName -ResourceGroupName $rgName -Status -ErrorAction Stop

        # Extract Power State (e.g., VM running, VM stopped)
        $powerState = ($vmInfo.Statuses | Where-Object { $_.Code -match "PowerState" }).DisplayStatus

        # Mark as Available
        $availability = "Available"
    }
    catch {
        # VM not found or inaccessible
        $powerState = "Unknown"
        $availability = "Unavailable or Not Found"
    }

    # Collect result
    $results += [PSCustomObject]@{
        SubscriptionId = $subscription
        ResourceGroup  = $rgName
        VMName         = $vmName
        PowerState     = $powerState
        Availability   = $availability
    }
}

# -------------------------
# Export Results
# -------------------------
$results | Export-Excel -Path $outputFile -AutoSize
Write-Host "`n✅ VM Status Report generated successfully at:`n$outputFile" -ForegroundColor Green
