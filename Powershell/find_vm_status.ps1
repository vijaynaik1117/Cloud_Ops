<#
.SYNOPSIS
    Verifies if a VM exists in the given SubscriptionId and ResourceGroup,
    and retrieves its Power State if available.

.DESCRIPTION
    Reads vm_list.xlsx containing columns: VMName, SubscriptionId, ResourceGroup.
    For each VM, it switches to the correct subscription, checks if the VM exists,
    and captures its power state or marks it as "Not Found".
#>

# -------------------------
# Load required modules
# -------------------------
Import-Module Az.Accounts -ErrorAction SilentlyContinue
Import-Module Az.Compute -ErrorAction SilentlyContinue
Import-Module ImportExcel -ErrorAction SilentlyContinue

# -------------------------
# Login to Azure
# -------------------------
if (-not (Get-AzContext)) {
    Write-Host "🔐 Logging into Azure..." -ForegroundColor Cyan
    Connect-AzAccount
}

# -------------------------
# Input/Output Paths
# -------------------------
$inputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"        # ✅ Update path
$outputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\VM_Status_Report.xlsx"

# -------------------------
# Import Excel Data
# -------------------------
try {
    $vmList = Import-Excel -Path $inputFile
} catch {
    Write-Host "❌ Failed to read Excel file. Ensure it’s a valid .xlsx format." -ForegroundColor Red
    exit
}

if (-not $vmList) {
    Write-Host "⚠️ No records found in Excel file. Please verify the content." -ForegroundColor Yellow
    exit
}

# -------------------------
# Initialize Results Array
# -------------------------
$results = @()

# -------------------------
# Process Each VM Entry
# -------------------------
foreach ($vm in $vmList) {
    $vmName       = $vm.VMName
    $subscription = $vm.SubscriptionId
    $rgName       = $vm.ResourceGroup

    Write-Host "`n🔍 Checking VM '$vmName' in Subscription '$subscription', RG '$rgName'..." -ForegroundColor Cyan

    try {
        # Switch subscription context
        Set-AzContext -SubscriptionId $subscription -ErrorAction Stop | Out-Null

        # Get VM (without status first for quick existence check)
        $vmInfo = Get-AzVM -Name $vmName -ResourceGroupName $rgName -ErrorAction Stop

        if ($vmInfo) {
            # Fetch detailed status info
            $vmStatus = Get-AzVM -Name $vmName -ResourceGroupName $rgName -Status -ErrorAction Stop
            $powerState = ($vmStatus.Statuses | Where-Object { $_.Code -match "PowerState" }).DisplayStatus

            $results += [PSCustomObject]@{
                SubscriptionId = $subscription
                ResourceGroup  = $rgName
                VMName         = $vmName
                FoundInPortal  = "Yes"
                PowerState     = $powerState
            }
        }
    }
    catch {
        # VM not found or access denied
        $results += [PSCustomObject]@{
            SubscriptionId = $subscription
            ResourceGroup  = $rgName
            VMName         = $vmName
            FoundInPortal  = "No"
            PowerState     = "Unknown or Not Found"
        }
    }
}

# -------------------------
# Export Results to Excel
# -------------------------
$results | Export-Excel -Path $outputFile -AutoSize
Write-Host "`n✅ VM Status Report generated successfully at:`n$outputFile" -ForegroundColor Green
