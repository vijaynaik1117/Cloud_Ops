Import-Module Az.Compute
Import-Module ImportExcel

$excelPath  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$reportPath = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AMA_Removal_Report.csv"
$csvPath    = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AMA_Removal_Report.xlsx"


$DryRun = $true   # <<< CHANGE TO $false FOR ACTUAL UNINSTALL

$results = @()

$vms = Import-Excel $excelPath

foreach ($vm in $vms) {

    $vmName = $vm.vmname
    $rgName = $vm.resourcegroup
    $subName = $vm.subscription

    Write-Host "======================================"
    Write-Host "VM: $vmName | Subscription: $subName"

    try {
        Set-AzContext -Subscription $subName -ErrorAction Stop

        $vmObj = Get-AzVM -Name $vmName -ResourceGroupName $rgName -Status -ErrorAction Stop

        $osType = $vmObj.StorageProfile.OSDisk.OSType
        $vmStatus = ($vmObj.Statuses | Where-Object Code -like "PowerState/*").DisplayStatus

        $extensions = Get-AzVMExtension -VMName $vmName -ResourceGroupName $rgName

        $ama = $extensions | Where-Object {
            $_.Name -in @("AzureMonitorWindowsAgent","AzureMonitorLinuxAgent")
        }

        $mma = $extensions | Where-Object { $_.Name -eq "MicrosoftMonitoringAgent" }
        $oms = $extensions | Where-Object { $_.Name -eq "OMSAgentForLinux" }

        $action = "Skipped"
        $reason = ""

        if (-not $ama) {
            $reason = "AMA not present"
        }
        else {
            if ($osType -eq "Windows" -and $mma) {
                if ($DryRun) {
                    $action = "DRY-RUN: Would remove MicrosoftMonitoringAgent"
                } else {
                    Remove-AzVMExtension -VMName $vmName -ResourceGroupName $rgName `
                        -Name "MicrosoftMonitoringAgent" -Force
                    $action = "Removed MicrosoftMonitoringAgent"
                }
            }
            elseif ($osType -eq "Linux" -and $oms) {
                if ($DryRun) {
                    $action = "DRY-RUN: Would remove OMSAgentForLinux"
                } else {
                    Remove-AzVMExtension -VMName $vmName -ResourceGroupName $rgName `
                        -Name "OMSAgentForLinux" -Force
                    $action = "Removed OMSAgentForLinux"
                }
            }
            else {
                $reason = "Legacy agent not present"
            }
        }

        $results += [PSCustomObject]@{
            VMName              = $vmName
            Subscription        = $subName
            ResourceGroup       = $rgName
            OSType              = $osType
            VMStatus            = $vmStatus
            AMA_Present         = [bool]$ama
            MMA_Present         = [bool]$mma
            OMS_Present         = [bool]$oms
            Action              = $action
            Reason              = $reason
            Timestamp           = (Get-Date)
        }
    }
    catch {
        $results += [PSCustomObject]@{
            VMName        = $vmName
            Subscription  = $subName
            ResourceGroup = $rgName
            OSType        = "Unknown"
            VMStatus      = "Unknown"
            AMA_Present   = "Unknown"
            MMA_Present   = "Unknown"
            OMS_Present   = "Unknown"
            Action        = "Failed"
            Reason        = $_.Exception.Message
            Timestamp     = (Get-Date)
        }
    }
}

# Export reports
$results | Export-Excel -Path $reportPath -AutoSize -WorksheetName "AMA_Migration"
$results | Export-Csv -Path $csvPath -NoTypeInformation

Write-Host "======================================"
Write-Host "Report generated:"
Write-Host $reportPath
Write-Host $csvPath
