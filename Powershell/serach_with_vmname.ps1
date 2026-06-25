# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_inventory_report.xlsx"

Connect-AzAccount

# -------- READ INPUT --------
$inputVMs = Import-Excel $InputFile
$results = @()

# -------- GET SUBSCRIPTIONS --------
$subscriptions = Get-AzSubscription

foreach ($vmInput in $inputVMs) {

    $vmName = $vmInput.VMName
    $found = $false

    Write-Host "`n🔍 Searching VM: $vmName" -ForegroundColor Cyan

    foreach ($sub in $subscriptions) {

        try {
            Set-AzContext -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null

            # Fetch VM with status
            $vm = Get-AzVM -Name $vmName -Status -ErrorAction SilentlyContinue

            if ($vm) {
                $found = $true

                # -------- STATUS --------
                $powerState = ($vm.Statuses | Where-Object {
                    $_.Code -like "PowerState/*"
                }).DisplayStatus

                switch ($powerState) {
                    "VM running"      { $status = "Running" }
                    "VM stopped"      { $status = "Stopped" }
                    "VM deallocated"  { $status = "Deallocated" }
                    default           { $status = "Unknown" }
                }

                # -------- OS --------
                $os = $vm.StorageProfile.OsDisk.OsType

                # -------- IP --------
                $ip = "N/A"

                try {
                    $nicId = $vm.NetworkProfile.NetworkInterfaces[0].Id
                    $nicName = ($nicId -split "/")[-1]

                    $nic = Get-AzNetworkInterface -Name $nicName -ResourceGroupName $vm.ResourceGroupName

                    $ip = $nic.IpConfigurations[0].PrivateIpAddress
                }
                catch {
                    $ip = "N/A"
                }

                # -------- RESULT --------
                $results += [PSCustomObject]@{
                    VMName            = $vmName
                    SubscriptionName  = $sub.Name
                    SubscriptionId    = $sub.Id
                    ResourceGroup     = $vm.ResourceGroupName
                    OS                = $os
                    Status            = $status
                    PrivateIP         = $ip
                }

                break   # Stop searching other subscriptions
            }
        }
        catch {
            continue
        }
    }

    # -------- NOT FOUND CASE --------
    if (-not $found) {
        $results += [PSCustomObject]@{
            VMName            = $vmName
            SubscriptionName  = "NotFound"
            SubscriptionId    = "NotFound"
            ResourceGroup     = "NotFound"
            OS                = "NotAvailable"
            Status            = "NotFound"
            PrivateIP         = "NotAvailable"
        }
    }
}

# -------- EXPORT --------
$results | Export-Excel -Path $OutputFile -AutoSize

Write-Host "`n✅ Report generated: $OutputFile" -ForegroundColor Green