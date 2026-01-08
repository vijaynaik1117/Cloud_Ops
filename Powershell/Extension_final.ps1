Import-Module Az.Compute
Import-Module ImportExcel

$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\extension.csv"
$Checkpoint  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_checkpoint.json"

$vms = Import-Excel -Path $InputFile

$results = @()
$processedSubs = @{}

# ---------- Load checkpoint ----------
$processedVMs = @{}
if (Test-Path $Checkpoint) {
    $processedVMs = Get-Content $Checkpoint | ConvertFrom-Json
}

foreach ($vm in $vms) {

    $vmKey = "$($vm.SubscriptionId)|$($vm.ResourceGroup)|$($vm.VMName)"

    # Skip already processed VMs
    if ($processedVMs.ContainsKey($vmKey)) {
        continue
    }

    try {
        # Switch subscription only when required
        if (-not $processedSubs.ContainsKey($vm.SubscriptionId)) {
            Set-AzContext -SubscriptionId $vm.SubscriptionId -ErrorAction Stop | Out-Null
            $processedSubs[$vm.SubscriptionId] = $true
        }

        # Get VM with status
        $vmObj = Get-AzVM `
            -Name $vm.VMName `
            -ResourceGroupName $vm.ResourceGroup `
            -Status `
            -ErrorAction Stop

        # ---------- VM Status ----------
        $powerStateCode = ($vmObj.Statuses |
            Where-Object { $_.Code -like "PowerState/*" } |
            Select-Object -ExpandProperty Code)

        switch ($powerStateCode) {
            "PowerState/running"     { $vmStatus = "VM running" }
            "PowerState/stopped"     { $vmStatus = "VM stopped" }
            "PowerState/deallocated" { $vmStatus = "VM deallocated" }
            default                  { $vmStatus = "Unknown" }
        }

        # ---------- Operating System ----------
        if ($vmFull.OsProfile.WindowsConfiguration) {
            $operatingSystem = "Windows"
        }
        elseif ($vmFull.OsProfile.LinuxConfiguration) {
            $operatingSystem = "Linux"
        }
        elseif ($vmFull.StorageProfile.OsDisk.OsType) {
            $operatingSystem = $vmFull.StorageProfile.OsDisk.OsType.ToString()
        }
        elseif ($vmFull.StorageProfile.ImageReference.Offer -match "Windows") {
            $operatingSystem = "Windows"
        }
        else {
            $operatingSystem = "Unknown"
        }

        # ---------- VM Extensions ----------
        $extensions = Get-AzVMExtension `
            -ResourceGroupName $vm.ResourceGroup `
            -VMName $vm.VMName `
            -ErrorAction SilentlyContinue

        if ($extensions) {
            foreach ($ext in $extensions) {
                $results += [PSCustomObject]@{
                    SubscriptionId     = $vm.SubscriptionId
                    ResourceGroup      = $vm.ResourceGroup
                    VMName             = $vm.VMName
                    VMStatus           = $vmStatus
                    "Operating System" = $operatingSystem
                    ItemType           = "Extension"
                    Name               = $ext.Name
                    Publisher          = $ext.Publisher
                    Type               = $ext.ExtensionType
                    Version            = $ext.TypeHandlerVersion
                    ProvisioningState  = $ext.ProvisioningState
                    ErrorDetails       = ""
                }
            }
        }

        # ---------- VM Applications ----------
        if ($vmObj.ApplicationProfile?.GalleryApplications) {
            foreach ($app in $vmObj.ApplicationProfile.GalleryApplications) {
                $results += [PSCustomObject]@{
                    SubscriptionId     = $vm.SubscriptionId
                    ResourceGroup      = $vm.ResourceGroup
                    VMName             = $vm.VMName
                    VMStatus           = $vmStatus
                    "Operating System" = $operatingSystem
                    ItemType           = "Application"
                    Name               = $app.PackageReferenceId
                    Publisher          = ""
                    Type               = "VMApplication"
                    Version            = $app.VersionId
                    ProvisioningState  = ""
                    ErrorDetails       = ""
                }
            }
        }

        # ---------- No Extensions / Apps ----------
        if (-not $extensions -and -not $vmObj.ApplicationProfile?.GalleryApplications) {
            $results += [PSCustomObject]@{
                SubscriptionId     = $vm.SubscriptionId
                ResourceGroup      = $vm.ResourceGroup
                VMName             = $vm.VMName
                VMStatus           = $vmStatus
                "Operating System" = $operatingSystem
                ItemType           = "None"
                Name               = ""
                Publisher          = ""
                Type               = ""
                Version            = ""
                ProvisioningState  = ""
                ErrorDetails       = "No extensions or applications found"
            }
        }

        # ---------- Save checkpoint ----------
        $processedVMs[$vmKey] = (Get-Date).ToString("s")
        $processedVMs | ConvertTo-Json | Set-Content $Checkpoint
    }
    catch {
        $results += [PSCustomObject]@{
            SubscriptionId     = $vm.SubscriptionId
            ResourceGroup      = $vm.ResourceGroup
            VMName             = $vm.VMName
            VMStatus           = "Unknown"
            "Operating System" = "Unknown"
            ItemType           = "Error"
            Name               = ""
            Publisher          = ""
            Type               = ""
            Version            = ""
            ProvisioningState  = ""
            ErrorDetails       = $_.Exception.Message
        }
    }
}

# ---------- Export CSV ----------
$results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "Inventory completed successfully" -ForegroundColor Green
Write-Host "CSV Report  : $OutputFile" -ForegroundColor Cyan
Write-Host "Checkpoint  : $Checkpoint" -ForegroundColor Yellow
