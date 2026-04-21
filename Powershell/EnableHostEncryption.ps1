# -------- CONFIG --------
$InputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\encryption_at_host_audit.csv"
$LogFile   = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\encryption_enable_log.csv"

Connect-AzAccount

$vms = Import-Csv $InputFile
$results = @()

# -------- Subscription Mapping --------
$subs = Get-AzSubscription
$subMap = @{}
foreach ($s in $subs) {
    $subMap[$s.Name] = $s.Id
    $subMap[$s.Id]   = $s.Id
}

# -------- Filter Disabled --------
$targetVMs = $vms | Where-Object { $_.EncryptionAtHost -eq "Disabled" }

# -------- Group by Subscription --------
$groupedVMs = $targetVMs | Group-Object Subscription

foreach ($group in $groupedVMs) {

    $subId = $subMap[$group.Name]

    if (-not $subId) {
        Write-Host "❌ Subscription not found: $($group.Name)" -ForegroundColor Red
        continue
    }

    Set-AzContext -SubscriptionId $subId | Out-Null

    foreach ($vm in $group.Group) {

        $vmName = $vm.VMName
        $rg     = $vm.ResourceGroup

        Write-Host "`n➡ Processing: $vmName" -ForegroundColor Cyan

        try {
            # Get VM
            $vmObj = Get-AzVM -Name $vmName -ResourceGroupName $rg -ErrorAction Stop

            # Skip if already enabled
            if ($vmObj.SecurityProfile.EncryptionAtHost -eq $true) {
                Write-Host "✔ Already enabled"
                continue
            }

            # -------- STOP VM --------
            Write-Host "⏸ Stopping VM..."
            Stop-AzVM -Name $vmName -ResourceGroupName $rg -Force

            # -------- WAIT FOR DEALLOCATED --------
            Write-Host "⏳ Waiting for deallocation..."
            do {
                Start-Sleep -Seconds 10
                $status = (Get-AzVM -Name $vmName -ResourceGroupName $rg -Status).Statuses |
                          Where-Object { $_.Code -like "PowerState/*" }
            } until ($status.DisplayStatus -eq "VM deallocated")

            Write-Host "✔ VM Deallocated"

            # -------- ENABLE ENCRYPTION --------
            $vmObj = Get-AzVM -Name $vmName -ResourceGroupName $rg
            $vmObj.SecurityProfile.EncryptionAtHost = $true

            Write-Host "🔧 Enabling EncryptionAtHost..."
            Update-AzVM -ResourceGroupName $rg -VM $vmObj -ErrorAction Stop

            Write-Host "✔ EncryptionAtHost Enabled"

            # -------- START VM --------
            Write-Host "▶ Starting VM..."
            Start-AzVM -Name $vmName -ResourceGroupName $rg

            $results += [PSCustomObject]@{
                VMName        = $vmName
                Subscription  = $group.Name
                ResourceGroup = $rg
                Status        = "Success"
            }

            Write-Host "✅ Completed: $vmName" -ForegroundColor Green
        }
        catch {
            Write-Host "❌ Failed: $vmName" -ForegroundColor Red

            $results += [PSCustomObject]@{
                VMName        = $vmName
                Subscription  = $group.Name
                ResourceGroup = $rg
                Status        = "Failed"
                Error         = $_.Exception.Message
            }
        }
    }
}

# -------- EXPORT --------
$results | Export-Csv $LogFile -NoTypeInformation

Write-Host "`n📄 Log: $LogFile"