<#
Creates FULL OS Disk snapshots for VMs listed in vm_list.xlsx.
Snapshot SKU auto-mapped based on OS Disk SKU.
Exports snapshot report to CSV.
#>

# Excel file path
$ExcelPath = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$ReportPath = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Snapshot_Report.csv"

# Import Excel
try {
    $vmList = Import-Excel -Path $ExcelPath
}
catch {
    throw "❌ Unable to read Excel file. Ensure ImportExcel module is installed."
}

# Azure Login
Connect-AzAccount -ErrorAction Stop

# Report collection
$results = @()

# Date format: dd_MM_yyyy
$DateSuffix = (Get-Date).ToString("dd_MM_yyyy_HH_mm")

foreach ($vm in $vmList) {

    $vmName = $vm.VMName
    $subId = $vm.SubscriptionId
    $rg = $vm.ResourceGroup

    Write-Host "`n➡ Processing VM: $vmName" -ForegroundColor Cyan

    try {
        # Set subscription
        Set-AzContext -SubscriptionId $subId | Out-Null

        # Fetch VM
        $vmObj = Get-AzVM -ResourceGroupName $rg -Name $vmName -ErrorAction Stop

        # OS Disk name
        $osDiskName = $vmObj.StorageProfile.OsDisk.Name
        if (-not $osDiskName) {
            throw "OS Disk not found."
        }

        # Fetch disk object
        $osDisk = Get-AzDisk -ResourceGroupName $rg -DiskName $osDiskName
        $osDiskSku = $osDisk.Sku.Name

        Write-Host "✔ OS Disk: $osDiskName (SKU: $osDiskSku)" -ForegroundColor Green

        # ---------------------------------------
        # SKU Mapping (Snapshot valid SKUs only)
        # ---------------------------------------
        switch ($osDiskSku) {
            "Premium_ZRS"     { $snapshotSku = "Premium_LRS" }
            "StandardSSD_ZRS" { $snapshotSku = "Standard_ZRS" }
            "StandardSSD_LRS" { $snapshotSku = "Standard_LRS" }
            "Premium_LRS"     { $snapshotSku = "Premium_LRS" }
            "Standard_LRS"    { $snapshotSku = "Standard_LRS" }
            default           { $snapshotSku = "Standard_LRS" }
        }

        Write-Host "📌 Snapshot SKU Selected: $snapshotSku" -ForegroundColor Yellow

        # Snapshot name (standard format)
        $snapshotName = "${vmName}_OSDisk_Snapshot_$DateSuffix"

        # ---------------------------------------
        # FULL SNAPSHOT CONFIG (Incremental = false)
        # ---------------------------------------
        $snapshotConfig = New-AzSnapshotConfig `
            -SourceUri $osDisk.Id `
            -Location $osDisk.Location `
            -CreateOption Copy `
            -SkuName $snapshotSku `
            -Incremental:$false

        # Create snapshot
        $snapshot = New-AzSnapshot `
            -ResourceGroupName $rg `
            -SnapshotName $snapshotName `
            -Snapshot $snapshotConfig

        Write-Host "✅ FULL Snapshot created: $snapshotName (SKU: $snapshotSku)" -ForegroundColor Green

        # Add entry to report
        $results += [PSCustomObject]@{
            VMName         = $vmName
            SubscriptionId = $subId
            ResourceGroup  = $rg
            OSDisk         = $osDiskName
            OSDiskSKU      = $osDiskSku
            SnapshotName   = $snapshotName
            SnapshotSKU    = $snapshotSku
            SnapshotType   = "Full"
            Status         = "Success"
            Timestamp      = (Get-Date)
        }

    }
    catch {
        $errorMsg = $_.Exception.Message
        Write-Host "❌ Failed for $vmName — $errorMsg" -ForegroundColor Red

        $results += [PSCustomObject]@{
            VMName         = $vmName
            SubscriptionId = $subId
            ResourceGroup  = $rg
            OSDisk         = "N/A"
            OSDiskSKU      = "N/A"
            SnapshotName   = "N/A"
            SnapshotSKU    = "N/A"
            SnapshotType   = "Full"
            Status         = "Failed: $errorMsg"
            Timestamp      = (Get-Date)
        }
    }
}

# Export CSV report
$results | Export-Csv -Path $ReportPath -NoTypeInformation -Force

Write-Host "`n📁 Snapshot Report saved at: $ReportPath" -ForegroundColor Yellow
