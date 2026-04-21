# -------- CONFIG --------
$InputFile  = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.csv"
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_stop_audit.csv"

Connect-AzAccount

$vms = Import-Csv $InputFile

$results = @()
$processedSubs = @{}

$startTime = (Get-Date).AddDays(-90)
$endTime   = Get-Date

foreach ($vm in $vms) {

    try {
        if (-not $processedSubs.ContainsKey($vm.SUBSCRIPTION)) {
            Set-AzContext -SubscriptionId $vm.SUBSCRIPTION | Out-Null
            $processedSubs[$vm.SUBSCRIPTION] = $true
        }

        Write-Host "Checking VM: $($vm.NAME)" -ForegroundColor Cyan

        # -------- Build EXACT Resource ID --------
        $resourceId = "/subscriptions/$($vm.SUBSCRIPTION)/resourceGroups/$($vm.'RESOURCE GROUP')/providers/Microsoft.Compute/virtualMachines/$($vm.NAME)"

        # -------- Get Logs --------
        $logs = Get-AzActivityLog `
            -StartTime $startTime `
            -EndTime $endTime `
            -ResourceId $resourceId `
            -WarningAction SilentlyContinue

        # -------- Filter STOP events --------
        $stopLogs = $logs | Where-Object {
            $_.OperationName.Value -in @(
                "Microsoft.Compute/virtualMachines/deallocate/action",
                "Microsoft.Compute/virtualMachines/powerOff/action"
            )
        }

        if ($stopLogs) {
            foreach ($log in $stopLogs) {
                $results += [PSCustomObject]@{
                    VMName         = $vm.NAME
                    SubscriptionId = $vm.SUBSCRIPTION
                    ResourceGroup  = $vm.'RESOURCE GROUP'
                    Operation      = $log.OperationName.Value
                    Caller         = $log.Caller
                    Status         = $log.Status.Value
                    TimeStamp      = $log.EventTimestamp
                }
            }
        }
        else {
            $results += [PSCustomObject]@{
                VMName         = $vm.NAME
                SubscriptionId = $vm.SUBSCRIPTION
                ResourceGroup  = $vm.'RESOURCE GROUP'
                Operation      = "No Stop Activity Found"
                Caller         = ""
                Status         = ""
                TimeStamp      = ""
            }
        }

    }
    catch {
        $results += [PSCustomObject]@{
            VMName         = $vm.NAME
            SubscriptionId = $vm.SUBSCRIPTION
            ResourceGroup  = $vm.'RESOURCE GROUP'
            Operation      = "Error"
            Caller         = $_.Exception.Message
            Status         = ""
            TimeStamp      = ""
        }
    }
}

$results | Sort-Object VMName, TimeStamp | Export-Csv -Path $OutputFile -NoTypeInformation

Write-Host "✅ Report generated: $OutputFile" -ForegroundColor Green