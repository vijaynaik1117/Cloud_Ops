# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_costcenter_report.csv"


# -------- LOGIN --------
Connect-AzAccount | Out-Null

# -------- READ INPUT --------
$vms = Import-Csv $InputFile

$results = @()
$processedSubs = @{}

foreach ($vm in $vms) {

    try {
        # Switch subscription only once
        if (-not $processedSubs.ContainsKey($vm.SUBSCRIPTION)) {
            Set-AzContext -SubscriptionId $vm.SUBSCRIPTION -ErrorAction Stop | Out-Null
            $processedSubs[$vm.SUBSCRIPTION] = $true
        }

        # -------- Get FULL VM --------
        $vmFull = Get-AzVM `
            -Name $vm.NAME `
            -ResourceGroupName $vm.'RESOURCE GROUP' `
            -ErrorAction Stop

        # -------- Get STATUS --------
        $vmStatusObj = Get-AzVM `
            -Name $vm.NAME `
            -ResourceGroupName $vm.'RESOURCE GROUP' `
            -Status `
            -ErrorAction Stop

        # -------- VM STATUS --------
        $powerState = ($vmStatusObj.Statuses |
            Where-Object { $_.Code -like "PowerState/*" } |
            Select-Object -ExpandProperty Code)

        switch ($powerState) {
            "PowerState/running"     { $status = "VM running" }
            "PowerState/stopped"     { $status = "VM stopped" }
            "PowerState/deallocated" { $status = "VM deallocated" }
            default                  { $status = "Unknown" }
        }

        # -------- LOCATION --------
        $location = $vmFull.Location

        # -------- OS DETECTION (Reliable) --------
        if ($vmFull.OsProfile.WindowsConfiguration) {
            $os = "Windows"
        }
        elseif ($vmFull.OsProfile.LinuxConfiguration) {
            $os = "Linux"
        }
        elseif ($vmFull.StorageProfile.OsDisk.OsType) {
            $os = $vmFull.StorageProfile.OsDisk.OsType.ToString()
        }
        elseif ($vmFull.StorageProfile.ImageReference.Offer -match "Windows") {
            $os = "Windows"
        }
        else {
            $os = "Unknown"
        }

        # -------- COSTCENTER TAG --------
        $costCenter = "Not Set"

        if ($vmFull.Tags -and $vmFull.Tags.ContainsKey("CostCenter")) {
            $costCenter = $vmFull.Tags["CostCenter"]
        }

        # -------- RESULT --------
        $results += [PSCustomObject]@{
            VMName        = $vm.NAME
            Subscription  = $vm.SUBSCRIPTION
            ResourceGroup = $vm.'RESOURCE GROUP'
            Status        = $status
            Location      = $location
            "Operating System" = $os
            CostCenter    = $costCenter
        }

    }
    catch {
        $results += [PSCustomObject]@{
            VMName        = $vm.NAME
            Subscription  = $vm.SUBSCRIPTION
            ResourceGroup = $vm.'RESOURCE GROUP'
            Status        = "Error"
            Location      = ""
            "Operating System" = ""
            CostCenter    = ""
            Error         = $_.Exception.Message
        }
    }
}

# -------- EXPORT --------
$results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "✅ Report generated: $OutputFile" -ForegroundColor Green