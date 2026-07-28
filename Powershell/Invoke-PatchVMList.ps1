<#
.SYNOPSIS
    Manually-triggered runbook: patches every VM listed in -VMListJson via native Azure VM
    Run Command, across as many subscriptions as the identity can see, and reports back
    LastReboot / UptimeDays / update counts / InstalledKBs / last Windows Update history /
    PendingReboot per machine.

.PARAMETER VMListJson
    JSON array, one object per VM. Example (exactly the schema you're passing in):

    [
        {
            "Subscription" : "hub-nl-hq-p-networking",
            "ResourceGroup": "rg-euw-nl-hq-t-privateaccess",
            "VMName": "NL-HQ-T-IT001"
        },
        {
            "Subscription" : "alz-it-lg-p-infor",
            "ResourceGroup": "rg-gwc-it-lg-p-infor",
            "VMName": "IT-LG-T-AP010"
        }
    ]

    "Subscription" is the subscription DISPLAY NAME (Set-AzContext -Subscription accepts
    either a name or a GUID, so this works as-is — no need to resolve it to an ID yourself).

.NOTES
    Managed Identity requirements:
      - Reader (or better) on every subscription referenced by "Subscription" above, so
        Set-AzContext can resolve it and Get-AzVM can see the VM.
      - Virtual Machine Contributor (or a custom role with just
        Microsoft.Compute/virtualMachines/runCommand/action) scoped to each ResourceGroup
        listed above.
#>

param(
    [Parameter(Mandatory = $true)]
    [string] $VMListJson
)

Disable-AzContextAutosave -Scope Process
Connect-AzAccount -Identity | Out-Null

$VMList = $VMListJson | ConvertFrom-Json
$AllResults = @()

# ---------------------------------------------------------------------------
# Guest-side script — installs updates via PSWindowsUpdate and reports back
# LastReboot / update counts / InstalledKBs / last-ever Windows Update / PendingReboot.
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

    # -MicrosoftUpdate is required — without it, PSWindowsUpdate only queries whatever the
    # OS's default Windows Update source is (often WSUS on a domain-joined box), which can
    # legitimately return zero updates even when Microsoft Update has some available.
    $Available = Get-WindowsUpdate -MicrosoftUpdate -AcceptAll -ErrorAction SilentlyContinue

    $InstallResult = Install-WindowsUpdate `
        -MicrosoftUpdate `
        -AcceptAll `
        -IgnoreReboot `
        -Verbose:$false `
        -ErrorAction SilentlyContinue

    $InstalledThisRun = @($InstallResult | Where-Object { $_.Result -eq "Installed" })
    $FailedThisRun    = @($InstallResult | Where-Object { $_.Result -ne "Installed" })

    # Full update history from the Windows Update Agent — answers "last Windows Update"
    # regardless of whether anything installed in this particular run.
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
# Main loop
# ---------------------------------------------------------------------------
foreach ($VM in $VMList)
{
    $VMName            = $VM.VMName
    $ResourceGroupName = $VM.ResourceGroup
    $SubscriptionName  = $VM.Subscription

    try
    {
        Set-AzContext -Subscription $SubscriptionName -ErrorAction Stop | Out-Null
    }
    catch
    {
        Write-Warning "Could not switch to subscription [$SubscriptionName] for VM [$VMName]: $($_.Exception.Message)"
        $AllResults += [PSCustomObject]@{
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
            Status                 = "Could not switch context: $($_.Exception.Message)"
        }
        continue
    }

    $ctx = Get-AzContext
    Write-Output "Processing VM [$VMName] in RG [$ResourceGroupName] (Subscription: $($ctx.Subscription.Name) / $($ctx.Subscription.Id))"

    try
    {
        # Fail fast, with a clear message, if the VM doesn't exist in this subscription/RG,
        # or if the identity doesn't have Reader here. Without -ErrorAction Stop, a failed
        # Az cmdlet just writes a non-terminating error and the variable stays $null — which
        # is exactly what produced "Cannot index into a null array." on the previous run.
        $vmObj = Get-AzVM -ResourceGroupName $ResourceGroupName -Name $VMName -ErrorAction Stop
        Write-Output "  Found VM resource: $($vmObj.Id)"

        $RunCommandResult = Invoke-AzVMRunCommand `
            -ResourceGroupName $ResourceGroupName `
            -VMName $VMName `
            -CommandId RunPowerShellScript `
            -ScriptString $PatchScript `
            -ErrorAction Stop

        if (-not $RunCommandResult -or -not $RunCommandResult.Value -or $RunCommandResult.Value.Count -eq 0)
        {
            throw "Invoke-AzVMRunCommand returned no output. The Azure VM Agent on this machine may not be Ready — check (Get-AzVM -ResourceGroupName $ResourceGroupName -Name $VMName -Status).VMAgent.Statuses."
        }

        $RawOutput = $RunCommandResult.Value[0].Message

        Write-Output "Raw Output:"
        Write-Output $RawOutput

        $JsonLine = ($RawOutput -split "`r?`n" |
            Where-Object { $_.Trim().StartsWith("{") } |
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
$AllResults | ConvertTo-Csv -NoTypeInformation | ForEach-Object { Write-Output $_ }

$AllResults
