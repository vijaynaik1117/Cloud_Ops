<#
.SYNOPSIS
    Remediates VMs that Azure Update Manager (AUM) cannot patch, by pushing
    OS-level update configuration through Run Command instead.

.DESCRIPTION
    Reads the action-list CSV produced by patch_compliance_report.py
    (--unsupported-only, or the "Action Needed" sheet exported to CSV) and,
    for every row whose RecommendedAction says "Run Command", pushes a script
    into the guest OS that turns on the guest's OWN update service:

        Windows -> Windows Update (WUAU policy keys) + immediate detection scan
        Linux   -> dnf-automatic / yum-cron / unattended-upgrades, whichever
                   matches the distro found on the box

    This does NOT try to make AUM manage the VM. It is the documented
    fallback for VMs where AUM's guest-patch readiness check has returned
    "Unsupported" (custom/unlisted image) or "UnableToDetermine" -- AUM
    cannot orchestrate the OS directly, so the OS is told to patch itself,
    and the resulting Windows Update / package-manager logs are what you
    then ship to Log Analytics for visibility.

    Works against both native Azure VMs (Invoke-AzVMRunCommand) and
    Azure Arc-enabled servers (New-AzConnectedMachineRunCommand) -- the
    ManagementType column in the CSV picks which API is used per row.

.PARAMETER ActionCsv
    Path to the action-list CSV (default: unsupported_vms_action_list.csv,
    the default filename written by patch_compliance_report.py).

.PARAMETER Mode
    Which OS families to remediate in this run: All (default), Windows, Linux.

.PARAMETER ResultsCsv
    Where to write per-machine outcomes (default: remediation_results.csv).

.PARAMETER WUServer
    Optional. If you run an internal WSUS server, pass its URL
    (e.g. http://wsus.contoso.com:8530) and Windows machines will be pointed
    at it instead of public Windows Update.

.EXAMPLE
    # See what would happen, touch nothing
    .\remediate_unsupported_vms.ps1 -WhatIf

.EXAMPLE
    # Remediate only the Windows machines from the default CSV
    .\remediate_unsupported_vms.ps1 -Mode Windows

.EXAMPLE
    # Remediate everything, point Windows machines at an internal WSUS
    .\remediate_unsupported_vms.ps1 -WUServer "http://wsus.contoso.com:8530"

.NOTES
    Requires: Az.Accounts, Az.Compute, Az.ConnectedMachine
        Install-Module Az.Accounts, Az.Compute, Az.ConnectedMachine -Scope CurrentUser
    Requires: an already-authenticated session (Connect-AzAccount) with at
    least Virtual Machine Contributor (Azure VMs) / Azure Connected Machine
    Resource Administrator (Arc machines) on the target subscriptions, since
    Run Command needs write, not just Reader.
#>

[CmdletBinding(SupportsShouldProcess = $true)]
param(
    [string] $ActionCsv = "unsupported_vms_action_list.csv",
    [ValidateSet("All", "Windows", "Linux")]
    [string] $Mode = "All",
    [string] $ResultsCsv = "remediation_results.csv",
    [string] $WUServer
)

$ErrorActionPreference = "Stop"

# ---------------------------------------------------------------------------
# Guest-side scripts
# ---------------------------------------------------------------------------

$WindowsScript = @'
$auKey = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate\AU"
New-Item -Path $auKey -Force | Out-Null
Set-ItemProperty -Path $auKey -Name "NoAutoUpdate" -Value 0 -Type DWord
Set-ItemProperty -Path $auKey -Name "AUOptions" -Value 4 -Type DWord          # 4 = auto download & schedule install
Set-ItemProperty -Path $auKey -Name "ScheduledInstallDay" -Value 0 -Type DWord # 0 = every day
Set-ItemProperty -Path $auKey -Name "ScheduledInstallTime" -Value 3 -Type DWord

if ($env:WU_SERVER) {
    $wuKey = "HKLM:\SOFTWARE\Policies\Microsoft\Windows\WindowsUpdate"
    New-Item -Path $wuKey -Force | Out-Null
    Set-ItemProperty -Path $wuKey -Name "WUServer" -Value $env:WU_SERVER
    Set-ItemProperty -Path $wuKey -Name "WUStatusServer" -Value $env:WU_SERVER
    Set-ItemProperty -Path $auKey -Name "UseWUServer" -Value 1 -Type DWord
}

Restart-Service wuauserv -Force -ErrorAction SilentlyContinue
try {
    (New-Object -ComObject Microsoft.Update.AutoUpdate).DetectNow()
} catch {
    Start-Process -FilePath "UsoClient.exe" -ArgumentList "StartScan" -ErrorAction SilentlyContinue
}
Write-Output "Windows Update policy applied; detection scan triggered."
'@

$LinuxScript = @'
#!/bin/bash
set -e
. /etc/os-release
echo "Detected distro: $ID"

case "$ID" in
  ubuntu|debian)
    apt-get update -y
    apt-get install -y unattended-upgrades
    dpkg-reconfigure -f noninteractive unattended-upgrades
    systemctl enable --now unattended-upgrades
    echo "unattended-upgrades enabled."
    ;;
  rhel|centos|almalinux|rocky)
    if command -v dnf >/dev/null 2>&1; then
      dnf install -y dnf-automatic
      sed -i 's/^apply_updates.*/apply_updates = yes/' /etc/dnf/automatic.conf
      systemctl enable --now dnf-automatic.timer
      echo "dnf-automatic enabled."
    else
      yum install -y yum-cron
      sed -i 's/^apply_updates.*/apply_updates = yes/' /etc/yum/yum-cron.conf
      systemctl enable --now yum-cron
      echo "yum-cron enabled."
    fi
    ;;
  sles|opensuse*)
    zypper install -y yast2-online-update-configuration
    echo "SUSE detected: configure via 'yast online_update_configuration' policy; manual step required."
    ;;
  *)
    echo "Unrecognized distro ($ID) - no auto-update mechanism configured, review manually."
    exit 1
    ;;
esac
'@

# ---------------------------------------------------------------------------
# Load + filter the action list
# ---------------------------------------------------------------------------

if (-not (Test-Path $ActionCsv)) {
    throw "Action CSV not found: $ActionCsv (generate it first with: python patch_compliance_report.py --unsupported-only)"
}

$rows = Import-Csv -Path $ActionCsv | Where-Object { $_.RecommendedAction -match "Run Command" }

if ($Mode -ne "All") {
    $rows = $rows | Where-Object { $_.OSType -match $Mode }
}

if (-not $rows) {
    Write-Host "No rows in $ActionCsv match Mode='$Mode' with a Run Command remediation. Nothing to do." -ForegroundColor Yellow
    return
}

Write-Host "$($rows.Count) machine(s) queued for remediation (Mode=$Mode)." -ForegroundColor Cyan

if ($WUServer) { $env:WU_SERVER = $WUServer }

$results = @()
$currentSub = $null

foreach ($row in $rows) {

    $target = "$($row.VMName) (sub: $($row.SubscriptionId), rg: $($row.ResourceGroup), $($row.ManagementType))"
    $status = "Skipped"
    $detail = ""

    try {
        if ($currentSub -ne $row.SubscriptionId) {
            # -Subscription accepts either a subscription Name or a GUID, so this works
            # whether the action-list CSV came from patch_compliance_report.py (real
            # subscription IDs) or from convert_patch_failures_to_action_list.py
            # (subscription names only, since that's all the source export has).
            Set-AzContext -Subscription $row.SubscriptionId | Out-Null
            $currentSub = $row.SubscriptionId
        }

        $isWindows = $row.OSType -match "win"
        $script = if ($isWindows) { $WindowsScript } else { $LinuxScript }

        if ($PSCmdlet.ShouldProcess($target, "Push OS-level update remediation via Run Command")) {

            if ($row.ManagementType -eq "Azure VM") {
                $commandId = if ($isWindows) { "RunPowerShellScript" } else { "RunShellScript" }
                $result = Invoke-AzVMRunCommand -ResourceGroupName $row.ResourceGroup `
                                                 -VMName $row.VMName `
                                                 -CommandId $commandId `
                                                 -ScriptString $script

                $status = "Submitted"
                $detail = ($result.Value | ForEach-Object { $_.Message }) -join " | "
            }
            elseif ($row.ManagementType -eq "Azure Arc") {
                $machine = Get-AzConnectedMachine -ResourceGroupName $row.ResourceGroup -Name $row.VMName
                $runName = "remediate-{0:yyyyMMddHHmmss}" -f (Get-Date)

                New-AzConnectedMachineRunCommand -MachineName $row.VMName `
                                                  -ResourceGroupName $row.ResourceGroup `
                                                  -RunCommandName $runName `
                                                  -Location $machine.Location `
                                                  -SourceScript $script `
                                                  -TimeoutInSecond 600 | Out-Null

                $status = "Submitted (async - check with Get-AzConnectedMachineRunCommand)"
                $detail = "RunCommandName=$runName"
            }
            else {
                $status = "Skipped"
                $detail = "Unrecognized ManagementType '$($row.ManagementType)'"
            }
        }
    }
    catch {
        $status = "Failed"
        $detail = $_.Exception.Message
        Write-Warning "$target -> $detail"
    }

    $results += [pscustomobject]@{
        Timestamp      = (Get-Date -Format "yyyy-MM-dd HH:mm:ss")
        VMName         = $row.VMName
        SubscriptionId = $row.SubscriptionId
        ResourceGroup  = $row.ResourceGroup
        ManagementType = $row.ManagementType
        OSType         = $row.OSType
        Status         = $status
        Detail         = $detail
    }
}

$results | Export-Csv -Path $ResultsCsv -NoTypeInformation
Write-Host "Done. Results written to $ResultsCsv" -ForegroundColor Green
Write-Host "Re-run patch_compliance_report.py after the next assessment cycle to confirm compliance improved." -ForegroundColor Cyan
