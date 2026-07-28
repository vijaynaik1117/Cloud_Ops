<#
.SYNOPSIS
    Parallel version: patches every VM listed in -VMListJson via native Azure VM Run Command,
    across multiple subscriptions, running -ThrottleLimit VMs concurrently.

.PARAMETER VMListJson
    Same schema as before:
    [
        { "Subscription": "hub-nl-hq-p-networking", "ResourceGroup": "rg-euw-nl-hq-t-privateaccess", "VMName": "NL-HQ-T-IT001" },
        { "Subscription": "alz-it-lg-p-infor",       "ResourceGroup": "rg-gwc-it-lg-p-infor",          "VMName": "IT-LG-T-AP010" }
    ]

.PARAMETER ThrottleLimit
    Max number of VMs patched at the same time. Default 5. Keep this modest — each VM's Run
    Command can itself take several minutes if there are updates to install.

.NOTES
    WHY NOT JUST Set-AzContext INSIDE THE PARALLEL BLOCK:
    Az PowerShell keeps its current subscription/context as process-wide state. ForEach-Object
    -Parallel runs its script block on multiple threads IN THE SAME PROCESS, so if each thread
    calls Set-AzContext or Connect-AzAccount itself, they race and stomp on each other's
    selected subscription — you'd get correct-looking log lines but cmdlets silently operating
    against the wrong subscription part of the time.

    The fix used here: resolve one AzContext object per unique subscription SEQUENTIALLY,
    before starting any parallel work, then pass each VM's specific context object into its
    thread via $using: and pin every Az cmdlet call to it with -DefaultProfile. No thread ever
    mutates the shared context, so there's no race condition.

    Requires PowerShell 7.x (Automation runbook Runtime Version 7.2, which you're already on).

.EXAMPLE
    Parameters when starting the runbook:
      VMListJson    = '[{"Subscription":"hub-nl-hq-p-networking","ResourceGroup":"rg-euw-nl-hq-t-privateaccess","VMName":"NL-HQ-T-IT001"},{"Subscription":"alz-it-lg-p-infor","ResourceGroup":"rg-gwc-it-lg-p-infor","VMName":"IT-LG-T-AP010"}]'
      ThrottleLimit = 5
#>

param(
    [Parameter(Mandatory = $true)]
    [string] $VMListJson,

    [int] $ThrottleLimit = 5
)

Disable-AzContextAutosave -Scope Process

$VMList = $VMListJson | ConvertFrom-Json
$subscriptionNames = $VMList.Subscription | Select-Object -Unique

if (-not $subscriptionNames -or $subscriptionNames.Count -eq 0)
{
    throw "VMListJson did not contain any 'Subscription' values."
}

# Pinning -Subscription on the very first connect avoids the "contains more than one
# active subscription" warning at its source, instead of just tolerating it.
Connect-AzAccount -Identity -Subscription $subscriptionNames[0] -ErrorAction Stop | Out-Null

# ---------------------------------------------------------------------------
# Resolve one context per unique subscription, SEQUENTIALLY, before any parallel work.
# ---------------------------------------------------------------------------
Write-Output "Resolving context for $($subscriptionNames.Count) subscription(s)..."
$contextsBySubscription = @{}

foreach ($subName in $subscriptionNames)
{
    try
    {
        Set-AzContext -Subscription $subName -ErrorAction Stop | Out-Null
        $contextsBySubscription[$subName] = Get-AzContext
        Write-Output "  Resolved: $subName -> $($contextsBySubscription[$subName].Subscription.Id)"
    }
    catch
    {
        Write-Warning "  Could not resolve subscription [$subName]: $($_.Exception.Message)"
        $contextsBySubscription[$subName] = $null
    }
}

# ---------------------------------------------------------------------------
# Guest-side script (unchanged from the sequential version)
# ---------------------------------------------------------------------------
$PatchScript = @'

try
{
    [Net.ServicePointManager]::SecurityProtocol =
    [Net.SecurityProtocolType]::Tls12

    if (!(Get-Module -ListAvailable -Name PSWindowsUpdate))
    {
        Install-PackageProvider NuGet -Force -Confirm:$false
        Set-PSRepository PSGallery -InstallationPolicy Trusted
        Install-Module PSWindowsUpdate -Force -Confirm:$false
    }

    Import-Module PSWindowsUpdate

    $Available = Get-WindowsUpdate -MicrosoftUpdate -AcceptAll -ErrorAction SilentlyContinue

    $InstallResult = Install-WindowsUpdate `
        -MicrosoftUpdate `
        -AcceptAll `
        -IgnoreReboot `
        -Verbose:$false `
        -ErrorAction SilentlyContinue

    $InstalledThisRun = @($InstallResult | Where-Object { $_.Result -eq "Installed" })
    $FailedThisRun    = @($InstallResult | Where-Object { $_.Result -ne "Installed" })

    $History = Get-WUHistory -ErrorAction SilentlyContinue | Sort-Object Date -Descending
    $LastUpdate = $History | Select-Object -First 1

    $Boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
    $Uptime = ((Get-Date) - $Boot).TotalDays

    $Pending = "No"
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending")
    {
        $Pending = "Yes"
    }

    $Result = [PSCustomObject]@{
        VMName                 = $env:COMPUTERNAME
        LastReboot             = $Boot.ToString("yyyy-MM-dd HH:mm:ss")
        UptimeDays             = [math]::Round($Uptime, 1)
        UpdatesFound           = @($Available).Count
        UpdatesInstalled       = $InstalledThisRun.Count
        UpdatesFailed          = $FailedThisRun.Count
        InstalledKBs           = ($InstalledThisRun.KB -join ",")
        LastWindowsUpdateDate  = if ($LastUpdate) { $LastUpdate.Date.ToString("yyyy-MM-dd HH:mm:ss") } else { "" }
        LastWindowsUpdateKB    = if ($LastUpdate) { $LastUpdate.KB } else { "" }
        LastWindowsUpdateTitle = if ($LastUpdate) { $LastUpdate.Title } else { "" }
        PendingReboot          = $Pending
    }

    $Result | ConvertTo-Json -Compress -Depth 3
}
catch
{
    [PSCustomObject]@{ Error = $_.Exception.Message } | ConvertTo-Json -Compress
}

'@

# ---------------------------------------------------------------------------
# Parallel loop — each thread gets its pre-built context via $using:, and pins every
# Az cmdlet call to it with -DefaultProfile. No thread calls Set-AzContext itself.
# ---------------------------------------------------------------------------
Write-Output "`nPatching $($VMList.Count) VM(s) with ThrottleLimit=$ThrottleLimit..."

$AllResults = $VMList | ForEach-Object -Parallel {

    $VM                = $_
    $PatchScript       = $using:PatchScript
    $contextsBySub     = $using:contextsBySubscription

    $VMName            = $VM.VMName
    $ResourceGroupName = $VM.ResourceGroup
    $SubscriptionName  = $VM.Subscription

    function New-FailureRow([string]$Message)
    {
        [PSCustomObject]@{
            Subscription           = $SubscriptionName
            ResourceGroup          = $ResourceGroupName
            VMName                 = $VMName
            LastReboot             = ""
            UptimeDays             = ""
            UpdatesFound           = ""
            UpdatesInstalled       = ""
            UpdatesFailed          = ""
            InstalledKBs           = ""
            LastWindowsUpdateDate  = ""
            LastWindowsUpdateKB    = ""
            LastWindowsUpdateTitle = ""
            PendingReboot          = ""
            Status                 = $Message
        }
    }

    $ctx = $contextsBySub[$SubscriptionName]
    if (-not $ctx)
    {
        Write-Warning "[$VMName] Subscription [$SubscriptionName] failed to resolve earlier — skipped."
        return New-FailureRow "Subscription [$SubscriptionName] could not be resolved."
    }

    Write-Output "[$VMName] Processing in RG [$ResourceGroupName], subscription [$($ctx.Subscription.Name)]"

    try
    {
        Get-AzVM -ResourceGroupName $ResourceGroupName -Name $VMName -DefaultProfile $ctx -ErrorAction Stop | Out-Null

        $RunCommandResult = Invoke-AzVMRunCommand `
            -ResourceGroupName $ResourceGroupName `
            -VMName $VMName `
            -CommandId RunPowerShellScript `
            -ScriptString $PatchScript `
            -DefaultProfile $ctx `
            -ErrorAction Stop

        if (-not $RunCommandResult -or -not $RunCommandResult.Value -or $RunCommandResult.Value.Count -eq 0)
        {
            return New-FailureRow "No output from Run Command — VM Agent may not be Ready."
        }

        $RawOutput = $RunCommandResult.Value[0].Message
        $JsonLine = ($RawOutput -split "`r?`n" |
            Where-Object { $_.Trim().StartsWith("{") } |
            Select-Object -First 1)

        if (-not $JsonLine)
        {
            return New-FailureRow "No JSON output returned."
        }

        $VMResult = $JsonLine | ConvertFrom-Json

        if ($VMResult.Error)
        {
            return New-FailureRow $VMResult.Error
        }

        [PSCustomObject]@{
            Subscription           = $ctx.Subscription.Name
            ResourceGroup          = $ResourceGroupName
            VMName                 = $VMResult.VMName
            LastReboot             = $VMResult.LastReboot
            UptimeDays             = $VMResult.UptimeDays
            UpdatesFound           = $VMResult.UpdatesFound
            UpdatesInstalled       = $VMResult.UpdatesInstalled
            UpdatesFailed          = $VMResult.UpdatesFailed
            InstalledKBs           = $VMResult.InstalledKBs
            LastWindowsUpdateDate  = $VMResult.LastWindowsUpdateDate
            LastWindowsUpdateKB    = $VMResult.LastWindowsUpdateKB
            LastWindowsUpdateTitle = $VMResult.LastWindowsUpdateTitle
            PendingReboot          = $VMResult.PendingReboot
            Status                 = "Success"
        }
    }
    catch
    {
        New-FailureRow $_.Exception.Message
    }

} -ThrottleLimit $ThrottleLimit

Write-Output ""
Write-Output "================ PATCH REPORT ================"
$AllResults | Format-Table -AutoSize

Write-Output ""
Write-Output "================ CSV OUTPUT =================="
$AllResults | ConvertTo-Csv -NoTypeInformation | ForEach-Object { Write-Output $_ }

$AllResults
