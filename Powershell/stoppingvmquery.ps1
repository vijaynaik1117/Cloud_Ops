# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\stopped_vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_stop_audit.csv"

Connect-AzAccount

$vms = Import-Csv -Path $InputFile

$results = @()
$currentSub = ""

$startTime = (Get-Date).AddDays(-90)
$endTime   = Get-Date

foreach ($vm in $vms) {

    $vmName = $vm.NAME
    $subId  = $vm.SUBSCRIPTION
    $rgName = $vm.'RESOURCE GROUP'

    try {

        if ([string]::IsNullOrWhiteSpace($vmName) -or 
            [string]::IsNullOrWhiteSpace($subId) -or 
            [string]::IsNullOrWhiteSpace($rgName)) {

            throw "Missing VM name, subscription ID, or resource group in CSV."
        }

        if ($currentSub -ne $subId) {
            Set-AzContext -SubscriptionId $subId -ErrorAction Stop | Out-Null
            $currentSub = $subId
        }

        Write-Host "Checking VM: $vmName in Subscription: $subId" -ForegroundColor Cyan

        $resourceId = "/subscriptions/$subId/resourceGroups/$rgName/providers/Microsoft.Compute/virtualMachines/$vmName"

        $logs = Get-AzActivityLog `
            -StartTime $startTime `
            -EndTime $endTime `
            -ResourceId $resourceId `
            -ErrorAction Stop

        $stopLogs = $logs | Where-Object {
            $_.OperationName.Value -in @(
                "Microsoft.Compute/virtualMachines/deallocate/action",
                "Microsoft.Compute/virtualMachines/powerOff/action"
            )
        }

        if ($stopLogs) {
            foreach ($log in $stopLogs) {
                $results += [PSCustomObject]@{
                    VMName         = $vmName
                    SubscriptionId = $subId
                    ResourceGroup  = $rgName
                    Operation      = $log.OperationName.Value
                    Caller         = $log.Caller
                    Status         = $log.Status.Value
                    TimeStamp      = $log.EventTimestamp
                }
            }
        }
        else {
            $results += [PSCustomObject]@{
                VMName         = $vmName
                SubscriptionId = $subId
                ResourceGroup  = $rgName
                Operation      = "No Stop Activity Found in Last 90 Days"
                Caller         = ""
                Status         = ""
                TimeStamp      = ""
            }
        }
    }
    catch {
        $results += [PSCustomObject]@{
            VMName         = $vmName
            SubscriptionId = $subId
            ResourceGroup  = $rgName
            Operation      = "Error"
            Caller         = $_.Exception.Message
            Status         = ""
            TimeStamp      = ""
        }
    }
}

$results |
    Sort-Object VMName, TimeStamp |
    Export-Csv -Path $OutputFile -NoTypeInformation -Encoding UTF8

Write-Host "Report generated successfully: $OutputFile" -ForegroundColor Green