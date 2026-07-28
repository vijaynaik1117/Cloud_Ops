<#
.SYNOPSIS
    Parallel patching with a forced reboot and post-reboot validation, done in three
    distinct steps per VM so a reboot can never break the Run Command that's supposed to
    report install results.

.DESCRIPTION
    Per VM:
      1. INSTALL — Install-WindowsUpdate -IgnoreReboot (never reboots itself), so this
         Run Command always completes cleanly and its JSON output is reliable.
      2. REBOOT — Restart-AzVM, an ARM/compute-level power action (same as clicking
         Restart in the portal), NOT a Run Command. This is the fix for the "Run command
         extension execution is in progress" 409 error: triggering a reboot FROM INSIDE a
         Run Command script can break that Run Command's own completion handshake and
         leave its extension permanently stuck, blocking every future Run Command against
         that VM until it's manually cleared. Restart-AzVM has nothing to do with the Run
         Command extension, so it can't get it stuck.
      3. VALIDATE (retried up to -ValidateRetryCount times) — confirms the reboot actually
         happened, confirms PendingReboot cleared, and reads real update history.

    Self-healing: if a Run Command call ever does hit "execution is in progress" (e.g. left
    over from an earlier run), the script detects it, removes the stuck extension, and
    retries once automatically instead of failing outright.

.PARAMETER VMListJson
    [
        { "Subscription": "hub-nl-hq-p-networking", "ResourceGroup": "rg-euw-nl-hq-t-privateaccess", "VMName": "NL-HQ-T-IT001" }
    ]

.PARAMETER ThrottleLimit
    Max VMs patched concurrently. Default 5.

.PARAMETER PostRebootGraceSeconds
    Extra wait after Restart-AzVM returns, before attempting validation — the VM reporting
    "running" and the guest OS/agent actually being ready are not the same moment. Default 120.

.PARAMETER ValidateRetryCount / ValidateRetryDelaySeconds
    Validation retries. Defaults: 5 / 60.
#>

param(
    [Parameter(Mandatory = $true)]
    [string] $VMListJson,

    [int] $ThrottleLimit = 5,
    [int] $PostRebootGraceSeconds = 120,
    [int] $ValidateRetryCount = 5,
    [int] $ValidateRetryDelaySeconds = 60
)

Disable-AzContextAutosave -Scope Process | Out-Null

$VMList = $VMListJson | ConvertFrom-Json
$subscriptionNames = $VMList.Subscription | Select-Object -Unique

if (-not $subscriptionNames -or $subscriptionNames.Count -eq 0)
{
    throw "VMListJson did not contain any 'Subscription' values."
}

Connect-AzAccount -Identity -Subscription $subscriptionNames[0] -ErrorAction Stop | Out-Null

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
# Guest-side script #1 — install updates only. -IgnoreReboot so this call always
# completes and reports back, regardless of whether a restart is needed.
# ---------------------------------------------------------------------------
$InstallScript = @'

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

    $pendingRebootPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending",
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired",
        "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\PendingFileRenameOperations"
    )
    $pendingReboot = $false
    foreach ($p in $pendingRebootPaths) { if (Test-Path $p) { $pendingReboot = $true; break } }

    $Result = [PSCustomObject]@{
        Status           = "Completed"
        UpdatesFound     = @($Available).Count
        UpdatesInstalled = $InstalledThisRun.Count
        UpdatesFailed    = $FailedThisRun.Count
        InstalledKBs     = ($InstalledThisRun.KB -join ",")
        PendingReboot    = $pendingReboot
    }

    $Result | ConvertTo-Json -Compress -Depth 3
}
catch
{
    [PSCustomObject]@{ Status = "Failed"; Error = $_.Exception.Message } | ConvertTo-Json -Compress
}

'@

# ---------------------------------------------------------------------------
# Guest-side script #2 — validate: confirm reboot happened, confirm pending-reboot
# cleared, and report real update history.
# ---------------------------------------------------------------------------
$ValidateScript = @'

try
{
    Import-Module PSWindowsUpdate -ErrorAction SilentlyContinue

    $Boot   = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime
    $Uptime = ((Get-Date) - $Boot)

    $pendingRebootPaths = @(
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending",
        "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired",
        "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager\PendingFileRenameOperations"
    )
    $pendingReboot = $false
    foreach ($p in $pendingRebootPaths) { if (Test-Path $p) { $pendingReboot = $true; break } }

    $History = Get-WUHistory -ErrorAction SilentlyContinue |
        Where-Object { $_.Date -gt (Get-Date).AddHours(-6) } |
        Sort-Object Date -Descending

    $LastUpdate = $History | Select-Object -First 1

    # RebootConfirmed: the machine came back up recently — a real signal the reboot we
    # just triggered via Restart-AzVM actually happened, not just that it was already up.
    $RebootConfirmed = $Uptime.TotalMinutes -lt 30

    $Result = [PSCustomObject]@{
        Status                 = "Validated"
        LastReboot             = $Boot.ToString("yyyy-MM-dd HH:mm:ss")
        UptimeMinutes          = [math]::Round($Uptime.TotalMinutes, 1)
        RebootConfirmed        = $RebootConfirmed
        PendingReboot          = if ($pendingReboot) { "Yes" } else { "No" }
        InstalledKBs           = (($History | Select-Object -ExpandProperty KB -Unique) -join ",")
        LastWindowsUpdateDate  = if ($LastUpdate) { $LastUpdate.Date.ToString("yyyy-MM-dd HH:mm:ss") } else { "" }
        LastWindowsUpdateKB    = if ($LastUpdate) { $LastUpdate.KB } else { "" }
        LastWindowsUpdateTitle = if ($LastUpdate) { $LastUpdate.Title } else { "" }
    }

    $Result | ConvertTo-Json -Compress -Depth 3
}
catch
{
    [PSCustomObject]@{ Status = "Failed"; Error = $_.Exception.Message } | ConvertTo-Json -Compress
}

'@

# ---------------------------------------------------------------------------
# Parallel loop
# ---------------------------------------------------------------------------
Write-Output "`nPatching $($VMList.Count) VM(s) with ThrottleLimit=$ThrottleLimit..."

$AllResults = $VMList | ForEach-Object -Parallel {

    $VM                = $_
    $InstallScript     = $using:InstallScript
    $ValidateScript    = $using:ValidateScript
    $contextsBySub     = $using:contextsBySubscription
    $PostRebootGraceSeconds    = $using:PostRebootGraceSeconds
    $ValidateRetryCount        = $using:ValidateRetryCount
    $ValidateRetryDelaySeconds = $using:ValidateRetryDelaySeconds

    $VMName            = $VM.VMName
    $ResourceGroupName = $VM.ResourceGroup
    $SubscriptionName  = $VM.Subscription

    function New-FailureRow([string]$Message)
    {
        [PSCustomObject]@{
            Subscription           = $SubscriptionName
            ResourceGroup          = $ResourceGroupName
            VMName                 = $VMName
            UpdatesFound           = ""
            UpdatesInstalled       = ""
            UpdatesFailed          = ""
            RebootConfirmed        = ""
            LastReboot             = ""
            UptimeMinutes          = ""
            InstalledKBs           = ""
            LastWindowsUpdateDate  = ""
            LastWindowsUpdateKB    = ""
            LastWindowsUpdateTitle = ""
            PendingReboot          = ""
            Status                 = $Message
        }
    }

    function Get-JsonFromRunCommandOutput($RawOutput)
    {
        if (-not $RawOutput) { return $null }
        $line = ($RawOutput -split "`r?`n" | Where-Object { $_.Trim().StartsWith("{") } | Select-Object -First 1)
        if (-not $line) { return $null }
        try { return ($line | ConvertFrom-Json) } catch { return $null }
    }

    # Self-healing wrapper: if Azure reports the Run Command extension is stuck
    # "in progress" (typically left over from an earlier run whose reboot broke its
    # completion handshake), remove the stuck extension and retry once automatically.
    function Invoke-RunCommandSafely($ResourceGroupName, $VMName, $ScriptString, $Context)
    {
        try
        {
            return Invoke-AzVMRunCommand -ResourceGroupName $ResourceGroupName -VMName $VMName `
                -CommandId RunPowerShellScript -ScriptString $ScriptString -DefaultProfile $Context -ErrorAction Stop
        }
        catch
        {
            if ($_.Exception.Message -notmatch "execution is in progress" -and $_.Exception.Message -notmatch "Conflict")
            {
                throw
            }

            Write-Output "[$VMName] Run Command extension appears stuck — clearing it and retrying once..."
            try
            {
                $stuckExtensions = Get-AzVMExtension -ResourceGroupName $ResourceGroupName -VMName $VMName `
                    -DefaultProfile $Context -ErrorAction SilentlyContinue |
                    Where-Object { $_.Publisher -like "Microsoft.CPlat.Core*" -or $_.ExtensionType -like "*RunCommand*" }

                foreach ($ext in $stuckExtensions)
                {
                    Write-Output "[$VMName]   Removing stuck extension [$($ext.Name)]..."
                    Remove-AzVMExtension -ResourceGroupName $ResourceGroupName -VMName $VMName -Name $ext.Name `
                        -DefaultProfile $Context -Force -ErrorAction SilentlyContinue | Out-Null
                }
            }
            catch
            {
                Write-Output "[$VMName]   Cleanup attempt itself failed: $($_.Exception.Message)"
            }

            Start-Sleep -Seconds 30
            return Invoke-AzVMRunCommand -ResourceGroupName $ResourceGroupName -VMName $VMName `
                -CommandId RunPowerShellScript -ScriptString $ScriptString -DefaultProfile $Context -ErrorAction Stop
        }
    }

    $ctx = $contextsBySub[$SubscriptionName]
    if (-not $ctx)
    {
        return New-FailureRow "Subscription [$SubscriptionName] could not be resolved."
    }

    # ---- Step 1: Install (never reboots itself) ----
    Write-Output "[$VMName] Installing updates (subscription: $($ctx.Subscription.Name))..."

    $installInfo = $null
    try
    {
        Get-AzVM -ResourceGroupName $ResourceGroupName -Name $VMName -DefaultProfile $ctx -ErrorAction Stop | Out-Null

        $installRunResult = Invoke-RunCommandSafely -ResourceGroupName $ResourceGroupName -VMName $VMName `
            -ScriptString $InstallScript -Context $ctx

        if ($installRunResult -and $installRunResult.Value -and $installRunResult.Value.Count -gt 0)
        {
            $installInfo = Get-JsonFromRunCommandOutput $installRunResult.Value[0].Message
        }
    }
    catch
    {
        return New-FailureRow "Install call failed: $($_.Exception.Message)"
    }

    if (-not $installInfo)
    {
        return New-FailureRow "Install call returned no usable output."
    }
    if ($installInfo.Status -eq "Failed")
    {
        return New-FailureRow "Install script reported an error: $($installInfo.Error)"
    }

    # ---- Step 2: Reboot at the ARM/compute level — NOT a Run Command ----
    Write-Output "[$VMName] Install complete (found $($installInfo.UpdatesFound), installed $($installInfo.UpdatesInstalled)). Rebooting via Restart-AzVM..."
    try
    {
        Restart-AzVM -ResourceGroupName $ResourceGroupName -Name $VMName -DefaultProfile $ctx -ErrorAction Stop | Out-Null
    }
    catch
    {
        return New-FailureRow "Updates installed, but Restart-AzVM failed: $($_.Exception.Message)"
    }

    Write-Output "[$VMName] Restart-AzVM returned. Waiting $PostRebootGraceSeconds s for the OS/agent to be fully ready before validating..."
    Start-Sleep -Seconds $PostRebootGraceSeconds

    # ---- Step 3: Validate (retried) ----
    $validateInfo = $null
    for ($attempt = 1; $attempt -le $ValidateRetryCount; $attempt++)
    {
        try
        {
            $validateRunResult = Invoke-RunCommandSafely -ResourceGroupName $ResourceGroupName -VMName $VMName `
                -ScriptString $ValidateScript -Context $ctx

            if ($validateRunResult -and $validateRunResult.Value -and $validateRunResult.Value.Count -gt 0)
            {
                $validateInfo = Get-JsonFromRunCommandOutput $validateRunResult.Value[0].Message
            }

            if ($validateInfo) { break }
        }
        catch
        {
            Write-Output "[$VMName] Validate attempt $attempt/$ValidateRetryCount failed: $($_.Exception.Message)"
        }

        if ($attempt -lt $ValidateRetryCount)
        {
            Start-Sleep -Seconds $ValidateRetryDelaySeconds
        }
    }

    if (-not $validateInfo)
    {
        return New-FailureRow "Updates installed and reboot triggered, but could not validate after $ValidateRetryCount attempt(s) — check the VM manually."
    }
    if ($validateInfo.Status -eq "Failed")
    {
        return New-FailureRow "Validation script errored: $($validateInfo.Error)"
    }

    $status = if ($validateInfo.RebootConfirmed -and $validateInfo.PendingReboot -eq "No") { "Success" }
              elseif (-not $validateInfo.RebootConfirmed) { "Warning: reboot not confirmed (uptime too high)" }
              else { "Warning: PendingReboot still Yes after reboot" }

    [PSCustomObject]@{
        Subscription           = $ctx.Subscription.Name
        ResourceGroup          = $ResourceGroupName
        VMName                 = $VMName
        UpdatesFound           = $installInfo.UpdatesFound
        UpdatesInstalled       = $installInfo.UpdatesInstalled
        UpdatesFailed          = $installInfo.UpdatesFailed
        RebootConfirmed        = $validateInfo.RebootConfirmed
        LastReboot             = $validateInfo.LastReboot
        UptimeMinutes          = $validateInfo.UptimeMinutes
        InstalledKBs           = $validateInfo.InstalledKBs
        LastWindowsUpdateDate  = $validateInfo.LastWindowsUpdateDate
        LastWindowsUpdateKB    = $validateInfo.LastWindowsUpdateKB
        LastWindowsUpdateTitle = $validateInfo.LastWindowsUpdateTitle
        PendingReboot          = $validateInfo.PendingReboot
        Status                 = $status
    }

} -ThrottleLimit $ThrottleLimit

Write-Output ""
Write-Output "================ PATCH REPORT ================"
$AllResults | Format-Table -AutoSize

Write-Output ""
Write-Output "================ CSV OUTPUT =================="
$AllResults | ConvertTo-Csv -NoTypeInformation | ForEach-Object { Write-Output $_ }

$AllResults
