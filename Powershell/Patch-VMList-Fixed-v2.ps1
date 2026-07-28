param(
    [Parameter(Mandatory=$true)]
    [string]$VMListJson
)

Disable-AzContextAutosave -Scope Process

Connect-AzAccount -Identity | Out-Null

$VMList = $VMListJson | ConvertFrom-Json

$AllResults = @()

foreach ($VM in $VMList)
{
    $VMName = $VM.VMName
    $ResourceGroupName = $VM.ResourceGroup

    # The identity can see more than one subscription in this tenant (that's what the
    # "contains more than one active subscription" warning at login was telling you) —
    # so pin the context explicitly per VM instead of relying on whichever subscription
    # Connect-AzAccount happened to default to. Add "SubscriptionId" to each entry in
    # your VMListJson; if it's omitted, whatever the current context already is gets used.
    if ($VM.SubscriptionId)
    {
        try
        {
            Set-AzContext -SubscriptionId $VM.SubscriptionId -ErrorAction Stop | Out-Null
        }
        catch
        {
            Write-Warning "Could not switch to subscription [$($VM.SubscriptionId)] for VM [$VMName]: $($_.Exception.Message)"
            $AllResults += [PSCustomObject]@{
                Subscription           = $VM.SubscriptionId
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
                Status                 = "Could not switch context: $($_.Exception.Message)"
            }
            continue
        }
    }
    $ctx = Get-AzContext

    Write-Output "Processing VM [$VMName] in RG [$ResourceGroupName] (Subscription: $($ctx.Subscription.Name) / $($ctx.Subscription.Id))"

    $PatchScript = @'

try
{
    [Net.ServicePointManager]::SecurityProtocol =
    [Net.SecurityProtocolType]::Tls12

    if (!(Get-Module -ListAvailable -Name PSWindowsUpdate))
    {
        Install-PackageProvider NuGet -Force -Confirm:$false

        Set-PSRepository PSGallery `
            -InstallationPolicy Trusted

        Install-Module `
            PSWindowsUpdate `
            -Force `
            -Confirm:$false
    }

    Import-Module PSWindowsUpdate

    # -MicrosoftUpdate is the key fix: without it, PSWindowsUpdate only queries whatever
    # the OS's default Windows Update source is (often WSUS on a domain-joined box), which
    # can legitimately return zero updates even when Microsoft Update has some available.
    $Available = Get-WindowsUpdate -MicrosoftUpdate -AcceptAll -ErrorAction SilentlyContinue

    # Install-WindowsUpdate's own return objects are the authoritative record of what THIS
    # run installed — more reliable than re-deriving it from Get-HotFix afterward, since
    # Get-HotFix (Win32_QuickFixEngineering) doesn't consistently reflect modern cumulative
    # updates or may lag before it refreshes.
    $InstallResult = Install-WindowsUpdate `
        -MicrosoftUpdate `
        -AcceptAll `
        -IgnoreReboot `
        -Verbose:$false `
        -ErrorAction SilentlyContinue

    $InstalledThisRun = @($InstallResult | Where-Object { $_.Result -eq "Installed" })
    $FailedThisRun    = @($InstallResult | Where-Object { $_.Result -ne "Installed" })

    # Full update history from the Windows Update Agent itself — this is what actually
    # answers "when/what was the last Windows Update", independent of today's run.
    $History = Get-WUHistory -ErrorAction SilentlyContinue |
        Sort-Object Date -Descending

    $LastUpdate = $History | Select-Object -First 1

    $Boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
    $Uptime = ((Get-Date) - $Boot).TotalDays

    $Pending = "No"
    if (Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending")
    {
        $Pending = "Yes"
    }

    $Result = [PSCustomObject]@{
        VMName              = $env:COMPUTERNAME
        LastReboot          = $Boot.ToString("yyyy-MM-dd HH:mm:ss")
        UptimeDays          = [math]::Round($Uptime,1)
        UpdatesFound        = @($Available).Count
        UpdatesInstalled    = $InstalledThisRun.Count
        UpdatesFailed       = $FailedThisRun.Count
        InstalledKBs        = ($InstalledThisRun.KB -join ",")
        LastWindowsUpdateDate = if ($LastUpdate) { $LastUpdate.Date.ToString("yyyy-MM-dd HH:mm:ss") } else { "" }
        LastWindowsUpdateKB   = if ($LastUpdate) { $LastUpdate.KB } else { "" }
        LastWindowsUpdateTitle = if ($LastUpdate) { $LastUpdate.Title } else { "" }
        PendingReboot       = $Pending
    }

    $Result | ConvertTo-Json -Compress -Depth 3
}
catch
{
    [PSCustomObject]@{
        Error = $_.Exception.Message
    } | ConvertTo-Json -Compress
}

'@

    try
    {
        $RunCommandResult = Invoke-AzVMRunCommand `
            -ResourceGroupName $ResourceGroupName `
            -VMName $VMName `
            -CommandId RunPowerShellScript `
            -ScriptString $PatchScript

        $RawOutput = $RunCommandResult.Value[0].Message

        Write-Output "Raw Output:"
        Write-Output $RawOutput

        $JsonLine = ($RawOutput -split "`r?`n" |
            Where-Object {
                $_.Trim().StartsWith("{")
            } |
            Select-Object -First 1)

        if (-not $JsonLine)
        {
            throw "No JSON output returned."
        }

        $VMResult = $JsonLine | ConvertFrom-Json

        if ($VMResult.Error)
        {
            throw $VMResult.Error
        }

        $AllResults += [PSCustomObject]@{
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
        $AllResults += [PSCustomObject]@{
            Subscription           = $ctx.Subscription.Name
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
            Status                 = $_.Exception.Message
        }
    }
}

Write-Output ""
Write-Output "================ PATCH REPORT ================"

$AllResults | Format-Table -AutoSize

Write-Output ""
Write-Output "================ CSV OUTPUT =================="

$AllResults | ConvertTo-Csv -NoTypeInformation |
ForEach-Object {
    Write-Output $_
}

$AllResults
