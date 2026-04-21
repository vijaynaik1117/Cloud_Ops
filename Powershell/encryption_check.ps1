# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\encryption_at_host_audit.csv"

Connect-AzAccount

$vms = Import-Csv $InputFile
$results = @()

# -------- Resolve Subscription Name → ID --------
$subs = Get-AzSubscription
$subMap = @{}
foreach ($s in $subs) {
    $subMap[$s.Name] = $s.Id
    $subMap[$s.Id]   = $s.Id
}

# -------- Group by Subscription --------
$groupedVMs = $vms | Group-Object SubscriptionId

foreach ($group in $groupedVMs) {

    $subInput = $group.Name
    $subId = $subMap[$subInput]

    if (-not $subId) {
        Write-Host "❌ Subscription not found: $subInput" -ForegroundColor Red
        continue
    }

    Write-Host "`n🔵 Switching to Subscription: $subInput" -ForegroundColor Yellow

    try {
        Set-AzContext -SubscriptionId $subId -ErrorAction Stop | Out-Null
    }
    catch {
        Write-Host "❌ Cannot access subscription: $subInput" -ForegroundColor Red
        continue
    }

    foreach ($vm in $group.Group) {

        $vmName = $vm.VMName
        $rg     = $vm.ResourceGroup

        Write-Host "➡ Processing VM: $vmName" -ForegroundColor Cyan

        try {
            $vmObj = Get-AzVM -ResourceGroupName $rg -Name $vmName -ErrorAction Stop

            $enc = $vmObj.SecurityProfile.EncryptionAtHost

            if (-not $enc) {
                $results += [PSCustomObject]@{
                    VMName           = $vmName
                    Subscription     = $subInput
                    ResourceGroup    = $rg
                    EncryptionAtHost = "Disabled"
                }
            }
            else {
                $results += [PSCustomObject]@{
                    VMName           = $vmName
                    Subscription     = $subInput
                    ResourceGroup    = $rg
                    EncryptionAtHost = "Enabled"
                }
            }
        }
        catch {
            $results += [PSCustomObject]@{
                VMName           = $vmName
                Subscription     = $subInput
                ResourceGroup    = $rg
                EncryptionAtHost = "Error"
                Error            = $_.Exception.Message
            }
        }
    }
}

# -------- Export --------
$results | Export-Csv $OutputFile -NoTypeInformation

Write-Host "`n✅ Report generated: $OutputFile" -ForegroundColor Green