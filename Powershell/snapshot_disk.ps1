# =====================================================================
# Script Name : Create Premium SSD ZRS Disks from Existing Data Disks
# Purpose     : Create Snapshot -> Create New Premium_ZRS Disk
# Naming      : <ExistingDiskName>_Zone_Ind
# Author      : Vijay Naik
# =====================================================================

Connect-AzAccount

# Input CSV
$InputCSV = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Disks.csv"

# Output Report
$OutputCSV = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\Zone_Ind_Disk_Report.csv"

$Results = @()

$DiskList = Import-Csv $InputCSV

foreach ($Item in $DiskList)
{
    try
    {
        Write-Host ""
        Write-Host "=================================================" -ForegroundColor Yellow
        Write-Host "Processing Disk : $($Item.DiskName)"
        Write-Host "=================================================" -ForegroundColor Yellow

        # Set Subscription
        Set-AzContext -SubscriptionId $Item.SubscriptionId | Out-Null

        # Get Source Disk
        $SourceDisk = Get-AzDisk `
            -ResourceGroupName $Item.ResourceGroupName `
            -DiskName $Item.DiskName `
            -ErrorAction Stop

        # Snapshot Name
        $SnapshotName = "$($SourceDisk.Name)-snap"

        # Remove old snapshot if exists (optional)
        $ExistingSnapshot = Get-AzSnapshot `
            -ResourceGroupName $Item.ResourceGroupName `
            -SnapshotName $SnapshotName `
            -ErrorAction SilentlyContinue

        if($ExistingSnapshot)
        {
            Write-Host "Snapshot already exists. Removing..." -ForegroundColor Yellow

            Remove-AzSnapshot `
                -ResourceGroupName $Item.ResourceGroupName `
                -SnapshotName $SnapshotName `
                -Force
        }

        Write-Host "Creating Snapshot..." -ForegroundColor Cyan

        # Create Snapshot Config
        $SnapshotConfig = New-AzSnapshotConfig `
            -Location $SourceDisk.Location `
            -CreateOption Copy `
            -SourceResourceId $SourceDisk.Id `
            -SkuName Standard_LRS

        # Create Snapshot
        $Snapshot = New-AzSnapshot `
            -ResourceGroupName $Item.ResourceGroupName `
            -SnapshotName $SnapshotName `
            -Snapshot $SnapshotConfig

        Write-Host "Snapshot Created : $SnapshotName" -ForegroundColor Green

        # New Disk Name
        $NewDiskName = "$($SourceDisk.Name)_Zone_Ind"

        Write-Host "New Disk Name : $NewDiskName" -ForegroundColor Cyan

        # Check if target disk already exists
        $ExistingDisk = Get-AzDisk `
            -ResourceGroupName $Item.ResourceGroupName `
            -DiskName $NewDiskName `
            -ErrorAction SilentlyContinue

        if($ExistingDisk)
        {
            throw "Disk $NewDiskName already exists."
        }

        Write-Host "Creating Premium SSD ZRS Disk..." -ForegroundColor Cyan

        # Create Premium SSD ZRS Disk Config
        $DiskConfig = New-AzDiskConfig `
            -Location $SourceDisk.Location `
            -CreateOption Copy `
            -SourceResourceId $Snapshot.Id `
            -SkuName Premium_ZRS

        # Create New Disk
        $NewDisk = New-AzDisk `
            -ResourceGroupName $Item.ResourceGroupName `
            -DiskName $NewDiskName `
            -Disk $DiskConfig

        Write-Host "Disk Created Successfully" -ForegroundColor Green

        $Results += [PSCustomObject]@{
            SubscriptionId = $Item.SubscriptionId
            ResourceGroup  = $Item.ResourceGroupName
            SourceDisk     = $SourceDisk.Name
            SourceSku      = $SourceDisk.Sku.Name
            SnapshotName   = $SnapshotName
            NewDiskName    = $NewDiskName
            NewDiskSku     = $NewDisk.Sku.Name
            Location       = $NewDisk.Location
            Status         = "SUCCESS"
        }
    }
    catch
    {
        Write-Host "Failed : $($Item.DiskName)" -ForegroundColor Red
        Write-Host $_.Exception.Message -ForegroundColor Red

        $Results += [PSCustomObject]@{
            SubscriptionId = $Item.SubscriptionId
            ResourceGroup  = $Item.ResourceGroupName
            SourceDisk     = $Item.DiskName
            SourceSku      = ""
            SnapshotName   = ""
            NewDiskName    = ""
            NewDiskSku     = ""
            Location       = ""
            Status         = $_.Exception.Message
        }
    }
}

# Export Report
$Results | Export-Csv $OutputCSV -NoTypeInformation

Write-Host ""
Write-Host "=================================================" -ForegroundColor Green
Write-Host "Completed Successfully"
Write-Host "Report : $OutputCSV"
Write-Host "=================================================" -ForegroundColor Green