<#

.SYNOPSIS

  DRY RUN: Identify subscription, resource group, OS, and status for VM names in an XLSX file.

  No changes are made to any resource.
 
.NOTES

  - Input XLSX must contain a column named "VMName".

  - Requires modules: Az.Accounts, Az.Compute, ImportExcel

#>
 
param(

    [Parameter(Mandatory = $true)]

    [string]$InputXlsx = "c:\Users\NaikVija\Scripts\vm_list.xlsx",   # Example: C:\Scripts\Input_Files\vm_list.xlsx
 
    [Parameter(Mandatory = $false)]

    [string]$OutputCsv = "c:\Users\NaikVija\Scripts\VM_DryRun_Report.csv",
 
    [Parameter(Mandatory = $false)]

    [string[]]$SubscriptionIds

)
 
Write-Host "=== DRY RUN: VM Subscription & Resource Group Report ===" -ForegroundColor Cyan
 
 
# -------------------------------------------------------------------

# Initial Checks

# -------------------------------------------------------------------

if (-not (Test-Path -Path $InputXlsx)) {

    throw "Input Excel file not found: $InputXlsx"

}
 
# Ensure needed modules exist

if (-not (Get-Module -ListAvailable -Name ImportExcel)) {

    throw "Module 'ImportExcel' is missing. Install using: Install-Module ImportExcel -Scope CurrentUser"

}
 
if (-not (Get-Module -ListAvailable -Name Az.Compute)) {

    throw "Module 'Az.Compute' is required. Run: Install-Module Az.Compute -Scope CurrentUser"

}
 
try {

    $ctx = Get-AzContext -ErrorAction Stop

} catch {

    throw "No Az context found. Run Connect-AzAccount first."

}
 
# Create output directory if needed

$outFolder = Split-Path -Path $OutputCsv -Parent

if (-not (Test-Path -Path $outFolder)) {

    Write-Host "Output folder not found. Creating: $outFolder"

    New-Item -ItemType Directory -Path $outFolder -Force | Out-Null

}
 
 
# -------------------------------------------------------------------

# Load VM List from XLSX

# -------------------------------------------------------------------

Write-Host "Loading VM list from Excel file: $InputXlsx"
 
$vmList = Import-Excel -Path $InputXlsx
 
if (-not ($vmList | Get-Member -Name VMName -MemberType NoteProperty)) {

    throw "Input Excel file must contain a column named 'VMName'."

}
 
$vmNames = $vmList |

    ForEach-Object { $_.VMName } |

    Where-Object { $_ -and $_.Trim() -ne "" } |

    Sort-Object -Unique
 
if ($vmNames.Count -eq 0) {

    throw "No VMName values found in the XLSX file."

}
 
Write-Host "Total unique VMs to validate: $($vmNames.Count)"
 
 
# Track unresolved VMs

$pendingVMs = @{}

foreach ($name in $vmNames) {

    $pendingVMs[$name.ToLower()] = $true

}
 
 
# -------------------------------------------------------------------

# Determine Subscriptions to Scan

# -------------------------------------------------------------------

if ($SubscriptionIds -and $SubscriptionIds.Count -gt 0) {

    Write-Host "Scanning selected subscriptions..."

    $subscriptions = foreach ($sid in $SubscriptionIds) {

        try {

            Get-AzSubscription -SubscriptionId $sid -ErrorAction Stop

        } catch {

            Write-Warning "Could not load subscription $sid. Skipping. Error: $($_.Exception.Message)"

        }

    }

    $subscriptions = $subscriptions | Where-Object { $_ }

} else {

    Write-Host "Scanning all accessible subscriptions..."

    $subscriptions = Get-AzSubscription

}
 
if (-not $subscriptions -or $subscriptions.Count -eq 0) {

    throw "No subscriptions available to scan."

}
 
Write-Host "Total subscriptions to scan: $($subscriptions.Count)"
 
 
# -------------------------------------------------------------------

# DRY-RUN Processing

# -------------------------------------------------------------------

$results = @()
 
foreach ($sub in $subscriptions) {
 
    Write-Host ""

    Write-Host "=== Scanning Subscription: $($sub.Name) ($($sub.Id)) ===" -ForegroundColor Yellow
 
    Set-AzContext -SubscriptionId $sub.Id | Out-Null
 
    $searchList = $pendingVMs.Keys | Where-Object { $pendingVMs[$_] -eq $true }
 
    foreach ($vmNameKey in $searchList) {
 
        $vmName = $vmNames | Where-Object { $_.ToLower() -eq $vmNameKey } | Select-Object -First 1
 
        # DRY RUN: Only read info, do not modify anything

        $vm = Get-AzVM -Name $vmName -ErrorAction SilentlyContinue
 
        if ($vm) {

            foreach ($v in $vm) {
 
                # Read Power State

                $powerState = $null

                $status = Get-AzVM -ResourceGroupName $v.ResourceGroupName -Name $v.Name -Status -ErrorAction SilentlyContinue

                if ($status) {

                    $pObj = $status.Statuses | Where-Object { $_.Code -like "PowerState*" }

                    if ($pObj) { $powerState = $pObj.DisplayStatus }

                }
 
                # Read OS

                $osType = $v.StorageProfile.OsDisk.OsType

                if (-not $osType) { $osType = "Unknown" }
 
                # Add to output

                $results += [PSCustomObject]@{

                    VMName           = $v.Name

                    ResourceGroup    = $v.ResourceGroupName

                    SubscriptionId   = $sub.Id

                    SubscriptionName = $sub.Name

                    Location         = $v.Location

                    VMSize           = $v.HardwareProfile.VmSize

                    PowerState       = $powerState

                    OS               = $osType

                    Status           = "Found (Dry Run)"

                }
 
                $pendingVMs[$vmNameKey] = $false

                Write-Host "Found: $($v.Name)  OS: $osType  Power: $powerState"

            }

        }

    }

}
 
 
# -------------------------------------------------------------------

# Add Missing VMs

# -------------------------------------------------------------------

foreach ($vmName in $vmNames) {
 
    if ($pendingVMs[$vmName.ToLower()]) {

        $results += [PSCustomObject]@{

            VMName           = $vmName

            ResourceGroup    = $null

            SubscriptionId   = $null

            SubscriptionName = $null

            Location         = $null

            VMSize           = $null

            PowerState       = $null

            OS               = $null

            Status           = "NotFound (Dry Run)"

        }

        Write-Warning "Not Found: $vmName"

    }

}
 
# -------------------------------------------------------------------

# Export Report

# -------------------------------------------------------------------

Write-Host ""

Write-Host "Exporting DRY RUN report to: $OutputCsv" -ForegroundColor Green
 
$results |

    Sort-Object VMName |

    Export-Csv -Path $OutputCsv -NoTypeInformation -Encoding UTF8
 
Write-Host ""

Write-Host "=== DRY RUN COMPLETED SUCCESSFULLY ===" -ForegroundColor Green

Write-Host "Report saved at: $OutputCsv"

 