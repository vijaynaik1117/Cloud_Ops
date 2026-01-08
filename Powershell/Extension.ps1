Import-Module Az.Compute
Import-Module ImportExcel

$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\extension.csv"

$vms = Import-Excel -Path $InputFile

$results = @()
$processedSubs = @{}

foreach ($vm in $vms) {

    try {
        # Switch subscription only once per subscription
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

        # Extract VM power state
        $vmStatus = ($vmObj.Statuses |
            Where-Object { $_.Code -like "PowerState/*" } |
            Select-Object -ExpandProperty DisplayStatus)

        if (-not $vmStatus) { $vmStatus = "Unknown" }

        # -------- Extensions --------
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
                    ItemType           = "Extension"
                    Name               = $ext.Name
                    Publisher          = $ext.Publisher
                    Type               = $ext.ExtensionType
                    Version            = $ext.TypeHandlerVersion
                    ProvisioningStateisoningState = $ext.ProvisioningState
                    ErrorDetails       = ""
                }
            }
        }

        # -------- VM Applications --------
        if ($vmObj.ApplicationProfile -and $vmObj.ApplicationProfile.GalleryApplications) {
            foreach ($app in $vmObj.ApplicationProfile.GalleryApplications) {
                $results += [PSCustomObject]@{
                    SubscriptionId     = $vm.SubscriptionId
                    ResourceGroup      = $vm.ResourceGroup
                    VMName             = $vm.VMName
                    VMStatus           = $vmStatus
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

        # -------- No Extensions / Apps --------
        if (-not $extensions -and -not $vmObj.ApplicationProfile.GalleryApplications) {
            $results += [PSCustomObject]@{
                SubscriptionId     = $vm.SubscriptionId
                ResourceGroup      = $vm.ResourceGroup
                VMName             = $vm.VMName
                VMStatus           = $vmStatus
                ItemType           = "None"
                Name               = ""
                Publisher          = ""
                Type               = ""
                Version            = ""
                ProvisioningState  = ""
                ErrorDetails       = "No extensions or applications found"
            }
        }

    }
    catch {
        $results += [PSCustomObject]@{
            SubscriptionId     = $vm.SubscriptionId
            ResourceGroup      = $vm.ResourceGroup
            VMName             = $vm.VMName
            VMStatus           = "Unknown"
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

# Export CSV
$results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "Report generated successfully:" -ForegroundColor Green
Write-Host $OutputFile -ForegroundColor Cyan
