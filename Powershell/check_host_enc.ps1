<#
.SYNOPSIS
Checks whether "Encryption at Host" is enabled for each VM listed in an Excel file.

.DESCRIPTION
This script reads a list of VMs from an Excel file and queries Azure to determine
if Encryption at Host is enabled. The results are saved to a CSV report.
#>

# ----------------------------
# 🔹 Prerequisites
# ----------------------------
# Requires Az PowerShell modules
# Install-Module Az -AllowClobber -Force
# Requires ImportExcel module if reading directly from Excel
# Install-Module ImportExcel -AllowClobber -Force
# ----------------------------

Import-Module Az.Accounts
Import-Module Az.Compute
Import-Module ImportExcel -ErrorAction SilentlyContinue

# Connect to Azure
Connect-AzAccount -ErrorAction Stop

# Path to your Excel file
$excelPath = "C:\Users\NaikVija\Scripts\vm_list.xlsx"

# Import VM list
# Expected columns: VMName, ResourceGroup, SubscriptionId
if (Get-Module -ListAvailable -Name ImportExcel) {
    $vmList = Import-Excel -Path $excelPath
} else {
    Write-Host "⚠️ ImportExcel module not found. Please export Excel as CSV and use Import-Csv instead." -ForegroundColor Yellow
    exit
}

# Prepare results array
$results = @()

Write-Host "🔍 Checking Encryption at Host status for VMs..." -ForegroundColor Cyan

foreach ($vm in $vmList) {
    $vmName = $vm.VMName
    $rgName = $vm.ResourceGroup
    $subId  = $vm.SubscriptionId

    try {
        # Set subscription context
        if ($subId) {
            Set-AzContext -SubscriptionId $subId -ErrorAction Stop | Out-Null
        }

        # Get VM details
        $vmDetails = Get-AzVM -Name $vmName -ResourceGroupName $rgName -ErrorAction Stop

        $encAtHost = $vmDetails.SecurityProfile.EncryptionAtHost

        # Handle null case
        if ($null -eq $encAtHost) {
            $encAtHost = "Not Configured"
        }

        $results += [PSCustomObject]@{
            SubscriptionId    = $subId
            ResourceGroupName = $rgName
            VMName            = $vmName
            EncryptionAtHost  = $encAtHost
            Location          = $vmDetails.Location
            VMSize            = $vmDetails.HardwareProfile.VmSize
        }

        Write-Host "✅ $vmName - EncryptionAtHost: $encAtHost" -ForegroundColor Green
    }
    catch {
        Write-Warning "⚠️ Failed to retrieve details for $vmName"
        $results += [PSCustomObject]@{
            SubscriptionId    = $subId
            ResourceGroupName = $rgName
            VMName            = $vmName
            EncryptionAtHost  = "Error/VM Not Found"
            Location          = ""
            VMSize            = ""
        }
    }
}

# Export to CSV
$outputPath = "C:\Users\NaikVija\Scripts\VM_EncryptionAtHost_Report.csv"
$results | Export-Csv -Path $outputPath -NoTypeInformation -Force

Write-Host "`n📄 Report exported to: $outputPath" -ForegroundColor Yellow
