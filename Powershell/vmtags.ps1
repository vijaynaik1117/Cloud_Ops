# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_inventory.csv"

# -------- LOGIN --------
Connect-AzAccount

# -------- READ INPUT --------
$vms = Import-Csv $InputFile

$results = @()
$processedSubs = @{}

foreach ($vm in $vms) {

    $vmName = $vm.NAME
    $subId  = $vm.SUBSCRIPTION
    $rg     = $vm.'RESOURCE GROUP'

    try {
        # -------- Switch Subscription --------
        if (-not $processedSubs.ContainsKey($subId)) {
            Set-AzContext -SubscriptionId $subId -ErrorAction Stop | Out-Null
            $processedSubs[$subId] = $true
        }

        # -------- Get FULL VM --------
        $vmFull = Get-AzVM -Name $vmName -ResourceGroupName $rg -ErrorAction Stop

        # -------- Get VM STATUS --------
        $vmStatusObj = Get-AzVM -Name $vmName -ResourceGroupName $rg -Status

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

        # -------- OS DETECTION --------
        if ($vmFull.StorageProfile.OSDisk.OsType) {
            $os = $vmFull.StorageProfile.OSDisk.OsType.ToString()
        }
        elseif ($vmFull.OSProfile.WindowsConfiguration) {
            $os = "Windows"
        }
        elseif ($vmFull.OSProfile.LinuxConfiguration) {
            $os = "Linux"
        }
        elseif ($vmFull.StorageProfile.ImageReference.Offer -match "Windows") {
            $os = "Windows"
        }
        else {
            $os = "Unknown"
        }

        # -------- TAGS --------
        if ($vmFull.Tags) {
            $tags = ($vmFull.Tags.GetEnumerator() | ForEach-Object {
                "$($_.Key)=$($_.Value)"
            }) -join "; "
        } else {
            $tags = "None"
        }

        # -------- EXTENSIONS --------
        $extList = @()
        try {
            $extensions = Get-AzVMExtension -ResourceGroupName $rg -VMName $vmName -ErrorAction SilentlyContinue
            foreach ($ext in $extensions) {
                $extList += "$($ext.Name)($($ext.ExtensionType)-$($ext.TypeHandlerVersion))"
            }
        } catch {}

        $extensionsStr = if ($extList.Count -gt 0) { $extList -join "; " } else { "None" }

        # -------- RESULT --------
        $results += [PSCustomObject]@{
            VMName         = $vmName
            Subscription   = $subId
            ResourceGroup  = $rg
            Status         = $status
            Location       = $location
            OperatingSystem= $os
            Tags           = $tags
            Extensions     = $extensionsStr
        }

    }
    catch {
        $results += [PSCustomObject]@{
            VMName         = $vmName
            Subscription   = $subId
            ResourceGroup  = $rg
            Status         = "Error"
            Location       = ""
            OperatingSystem= ""
            Tags           = ""
            Extensions     = ""
            Error          = $_.Exception.Message
        }
    }
}

# -------- EXPORT --------
$results | Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "✅ Inventory generated: $OutputFile" -ForegroundColor Green