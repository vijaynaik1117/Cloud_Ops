# ---------- CONFIG ----------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_costcenter_new_report.csv"

# ---------- LOGIN ----------
Connect-AzAccount

# ---------- READ INPUT ----------
$vms = Import-Csv -Path $InputFile

$results = @()
$processedSubs = @{}

foreach ($vm in $vms) {

    try {
        # Switch subscription only when required
        if (-not $processedSubs.ContainsKey($vm.SUBSCRIPTION)) {
            Set-AzContext -SubscriptionId $vm.SUBSCRIPTION -ErrorAction Stop | Out-Null
            $processedSubs[$vm.SUBSCRIPTION] = $true
        }

        # ---------- GET VM (FULL) ----------
        $vmObj = Get-AzVM -Name $vm.NAME -ResourceGroupName $vm.'RESOURCE GROUP' -ErrorAction Stop

        # ---------- GET STATUS ----------
        $vmStatusObj = Get-AzVM -Name $vm.NAME -ResourceGroupName $vm.'RESOURCE GROUP' -Status

        $powerState = ($vmStatusObj.Statuses |
            Where-Object { $_.Code -like "PowerState/*" } |
            Select-Object -ExpandProperty Code)

        switch ($powerState) {
            "PowerState/running"     { $status = "VM running" }
            "PowerState/stopped"     { $status = "VM stopped" }
            "PowerState/deallocated" { $status = "VM deallocated" }
            default                  { $status = "Unknown" }
        }

        # ---------- LOCATION ----------
        $location = $vmObj.Location

        # ---------- OS DETECTION ----------
        if ($vmObj.OsProfile.WindowsConfiguration) {
            $os = "Windows"
        }
        elseif ($vmObj.OsProfile.LinuxConfiguration) {
            $os = "Linux"
        }
        elseif ($vmObj.StorageProfile.OsDisk.OsType) {
            $os = $vmObj.StorageProfile.OsDisk.OsType.ToString()
        }
        else {
            $os = "Unknown"
        }

        # ---------- TAGS ----------
        $tags = $vmObj.Tags

        $costCenter = if ($tags.ContainsKey("CostCenter")) { $tags["CostCenter"] } else { "" }
        $approver   = if ($tags.ContainsKey("Approver"))   { $tags["Approver"] }   else { "" }
        $owner      = if ($tags.ContainsKey("Owner"))      { $tags["Owner"] }      else { "" }

        # ---------- RESULT ----------
        $results += [PSCustomObject]@{
            VMName        = $vm.NAME
            Subscription  = $vm.SUBSCRIPTION
            ResourceGroup = $vm.'RESOURCE GROUP'
            Status        = $status
            Location      = $location
            OperatingSystem = $os
            CostCenter    = $costCenter
            Approver      = $approver
            Owner         = $owner
            Error         = ""
        }
    }
    catch {
        $results += [PSCustomObject]@{
            VMName        = $vm.NAME
            Subscription  = $vm.SUBSCRIPTION
            ResourceGroup = $vm.'RESOURCE GROUP'
            Status        = "Error"
            Location      = ""
            OperatingSystem = ""
            CostCenter    = ""
            Approver      = ""
            Owner         = ""
            Error         = $_.Exception.Message
        }
    }
}

# ---------- EXPORT ----------
$results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "✅ Report generated: $OutputFile" -ForegroundColor Green