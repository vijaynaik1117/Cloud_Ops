param(
    [Parameter(Mandatory=$true)]
    [string]$VMListJson
)

Disable-AzContextAutosave -Scope Process

Connect-AzAccount -Identity

$ctx = Get-AzContext

$VMList = $VMListJson | ConvertFrom-Json

$AllResults = @()

foreach ($VM in $VMList)
{
    $VMName = $VM.VMName
    $ResourceGroupName = $VM.ResourceGroup

    Write-Output "Processing VM [$VMName] in RG [$ResourceGroupName]"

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

    # Scan and install updates
    Install-WindowsUpdate `
        -AcceptAll `
        -IgnoreReboot

    $Boot = (Get-CimInstance Win32_OperatingSystem).LastBootUpTime

    $Uptime = ((Get-Date) - $Boot).TotalDays

    $KBs = Get-HotFix |
        Where-Object {
            $_.InstalledOn -gt (Get-Date).AddDays(-7)
        }

    $Pending = "No"

    if(Test-Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending")
    {
        $Pending = "Yes"
    }

    $Result = [PSCustomObject]@{
        VMName        = $env:COMPUTERNAME
        LastReboot    = $Boot.ToString("yyyy-MM-dd HH:mm:ss")
        UptimeDays    = [math]::Round($Uptime,1)
        InstalledKBs  = ($KBs.HotFixID -join ",")
        PendingReboot = $Pending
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
            Subscription   = $ctx.Subscription.Name
            ResourceGroup  = $ResourceGroupName
            VMName         = $VMResult.VMName
            LastReboot     = $VMResult.LastReboot
            UptimeDays     = $VMResult.UptimeDays
            InstalledKBs   = $VMResult.InstalledKBs
            PendingReboot  = $VMResult.PendingReboot
            Status         = "Success"
        }
    }
    catch
    {
        $AllResults += [PSCustomObject]@{
            Subscription   = $ctx.Subscription.Name
            ResourceGroup  = $ResourceGroupName
            VMName         = $VMName
            LastReboot     = ""
            UptimeDays     = ""
            InstalledKBs   = ""
            PendingReboot  = ""
            Status         = $_.Exception.Message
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
