Import-Module Az.Compute
Import-Module ImportExcel

$DryRun     = $false   # CHANGE TO $false TO EXECUTE
$ExcelPath = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$ReportCsv = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AMA_Removal_Report.csv"
$ReportXls = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\AMA_Removal_Report.xlsx"

$vms = Import-Excel $ExcelPath
$results = @()

foreach ($vm in $vms) {

    $vmName = $vm.vmname
    $rgName = $vm.resourcegroup
    $subName = $vm.subscription

    Write-Host "----------------------------------------"
    Write-Host "VM: $vmName | Subscription: $subName"

    $result = [ordered]@{
        VMName           = $vmName
        Subscription     = $subName
        ResourceGroup    = $rgName
        OSType           = ""
        AMA_Present      = ""
        ActionTaken      = ""
        Status           = ""
        Message          = ""
    }

    try {
        Set-AzContext -Subscription $subName -ErrorAction Stop

        $vmObj = Get-AzVM -Name $vmName -ResourceGroupName $rgName -ErrorAction Stop
        $osType = $vmObj.StorageProfile.OSDisk.OSType
        $result.OSType = $osType

        $extensions = Get-AzVMExtension -VMName $vmName -ResourceGroupName $rgName

        $ama = $extensions | Where-Object {
            $_.Name -eq "AzureMonitorWindowsAgent" -or
            $_.Name -eq "AzureMonitorLinuxAgent"
        }

        if (-not $ama) {
            $result.AMA_Present = "No"
            $result.ActionTaken = "Skipped"
            $result.Status = "Success"
            $result.Message = "AMA not present"
            Write-Host "AMA not present → Skipping" -ForegroundColor Yellow
            $results += New-Object psobject -Property $result
            continue
        }

        $result.AMA_Present = "Yes"

        if ($osType -eq "Windows") {
            $agent = "MicrosoftMonitoringAgent"
        }
        else {
            $agent = "OMSAgentForLinux"
        }

        if ($DryRun) {
            $result.ActionTaken = "Dry-Run (Would remove $agent)"
            $result.Status = "Preview"
            $result.Message = "No changes made"
            Write-Host "[DRY-RUN] Would remove $agent" -ForegroundColor Cyan
        }
        else {
            Write-Host "Removing $agent..." -ForegroundColor Green
            Remove-AzVMExtension `
                -VMName $vmName `
                -ResourceGroupName $rgName `
                -Name $agent `
                -Force

            $result.ActionTaken = "Removed $agent"
            $result.Status = "Success"
            $result.Message = "Extension removed"
        }
    }
    catch {
        $result.Status = "Failed"
        $result.Message = $_.Exception.Message
        Write-Warning "Error: $($_.Exception.Message)"
    }

    $results += New-Object psobject -Property $result
}

# Export reports
$results | Export-Csv $ReportCsv -NoTypeInformation -Force
$results | Export-Excel $ReportXls -AutoSize -BoldTopRow -FreezeTopRow

Write-Host "========================================"
Write-Host "Report generated:"
Write-Host $ReportCsv
Write-Host $ReportXls
