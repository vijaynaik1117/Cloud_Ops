# ============================================================
# Vm_Info.ps1
# Fetches VM details including OSType, PrivateIP, PublicIP
# Works for deallocated VMs, not-found VMs, cross-subscription
# ============================================================

param(
    [Parameter(Mandatory=$true)]
    [string]$VMListPath,
    [Parameter(Mandatory=$false)]
    [string]$OutputPath = "VM_Report_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
)

# ── Ensure Az module is available ────────────────────────────
$requiredModules = @("Az.Accounts","Az.Compute","Az.Network")
foreach ($mod in $requiredModules) {
    if (-not (Get-Module -ListAvailable -Name $mod)) {
        Write-Host "Installing module: $mod" -ForegroundColor Yellow
        Install-Module -Name $mod -Scope CurrentUser -Force -AllowClobber
    }
    Import-Module $mod -ErrorAction SilentlyContinue
}

# ── Connect to Azure if not already ──────────────────────────
$context = Get-AzContext
if (-not $context) {
    Write-Host "Not logged in. Running Connect-AzAccount..." -ForegroundColor Yellow
    Connect-AzAccount
}

# ── Validate input file ───────────────────────────────────────
if (-not (Test-Path $VMListPath)) {
    Write-Error "Input file not found: $VMListPath"
    exit 1
}

# ── Load VM names ─────────────────────────────────────────────
$vmNames = Import-Csv -Path $VMListPath
if (-not $vmNames -or $vmNames.Count -eq 0) {
    Write-Error "No VM names found in: $VMListPath"
    exit 1
}

Write-Host "======================================================"  -ForegroundColor Cyan
Write-Host "VM Info Collection Started"                               -ForegroundColor Cyan
Write-Host "Input File   : $VMListPath"                              -ForegroundColor Cyan
Write-Host "Output File  : $OutputPath"                              -ForegroundColor Cyan
Write-Host "Total VMs    : $($vmNames.Count)"                        -ForegroundColor Cyan
Write-Host "======================================================"  -ForegroundColor Cyan

# ── Get all subscriptions once ────────────────────────────────
Write-Host "`nFetching all accessible subscriptions..." -ForegroundColor Cyan
$subscriptions = Get-AzSubscription
Write-Host "Subscriptions found: $($subscriptions.Count)" -ForegroundColor Cyan

# ── Results collector ─────────────────────────────────────────
$results = [System.Collections.Generic.List[PSCustomObject]]::new()

# ── Helper: safely get tag value ──────────────────────────────
function Get-TagValue {
    param(
        [hashtable]$Tags,
        [string]$Key
    )
    if ($Tags -and $Tags.ContainsKey($Key)) {
        return $Tags[$Key]
    }
    return ""
}

# ── Helper: get OS type from VM object ────────────────────────
function Get-OSType {
    param($VM)
    $osType = ""
    # Method 1: StorageProfile — works even when deallocated
    if ($VM.StorageProfile -and $VM.StorageProfile.OsDisk -and $VM.StorageProfile.OsDisk.OsType) {
        $osType = $VM.StorageProfile.OsDisk.OsType.ToString()
        return $osType
    }
    # Method 2: OSProfile — only available on running VMs
    if ($VM.OSProfile) {
        if ($VM.OSProfile.WindowsConfiguration) { return "Windows" }
        if ($VM.OSProfile.LinuxConfiguration)   { return "Linux"   }
    }
    # Method 3: Instance view tags / image reference
    if ($VM.StorageProfile.ImageReference) {
        $offer = $VM.StorageProfile.ImageReference.Offer
        $sku   = $VM.StorageProfile.ImageReference.Sku
        if ($offer -match "windows" -or $sku -match "windows") { return "Windows" }
        if ($offer -match "linux"   -or $sku -match "linux"  ) { return "Linux"   }
        if ($offer -match "ubuntu"  -or $sku -match "ubuntu" ) { return "Linux"   }
        if ($offer -match "centos"  -or $sku -match "centos" ) { return "Linux"   }
        if ($offer -match "rhel"    -or $sku -match "rhel"   ) { return "Linux"   }
        if ($offer -match "debian"  -or $sku -match "debian" ) { return "Linux"   }
        if ($offer -match "suse"    -or $sku -match "suse"   ) { return "Linux"   }
        if ($offer -match "2016"    -or
            $offer -match "2019"    -or
            $offer -match "2022"    -or
            $offer -match "WindowsServer") { return "Windows" }
    }
    return $osType
}

# ── Helper: get VM power state ────────────────────────────────
function Get-PowerState {
    param($VM)
    # -Status flag populates Statuses array
    if ($VM.Statuses) {
        $ps = $VM.Statuses | Where-Object { $_.Code -like "PowerState/*" }
        if ($ps) { return $ps.DisplayStatus }
    }
    # Fallback for older Az module
    if ($VM.PowerState) { return $VM.PowerState }
    return "Unknown"
}

# ── Helper: get Private and Public IP from VM ─────────────────
function Get-VMIpAddresses {
    param($VM)

    $privateIP = ""
    $publicIP  = ""

    $nicRefs = $VM.NetworkProfile.NetworkInterfaces
    if (-not $nicRefs -or $nicRefs.Count -eq 0) {
        Write-Warning "    No NICs attached to VM: $($VM.Name)"
        return @{ PrivateIP = $privateIP; PublicIP = $publicIP }
    }

    foreach ($nicRef in $nicRefs) {

        $nicId = $nicRef.Id
        if (-not $nicId) { continue }

        # Parse RG and Name from the full NIC resource ID
        # Format: /subscriptions/{sub}/resourceGroups/{rg}/providers
        #         /Microsoft.Network/networkInterfaces/{name}
        $nicParts = $nicId -split "/"
        if ($nicParts.Count -lt 9) {
            Write-Warning "    Unexpected NIC ID format: $nicId"
            continue
        }

        $nicRG   = $nicParts[4]
        $nicName = $nicParts[-1]

        Write-Host "    Fetching NIC: $nicName (RG: $nicRG)" -ForegroundColor DarkGray

        try {
            $nic = Get-AzNetworkInterface `
                -ResourceGroupName $nicRG `
                -Name $nicName `
                -ErrorAction Stop
        } catch {
            Write-Warning "    Failed to fetch NIC $nicName : $($_.Exception.Message)"
            continue
        }

        if (-not $nic.IpConfigurations) {
            Write-Warning "    No IP configurations on NIC: $nicName"
            continue
        }

        foreach ($ipConfig in $nic.IpConfigurations) {

            # ── Private IP ────────────────────────────────────
            # Always present even when VM is deallocated
            if ($ipConfig.PrivateIpAddress -and $privateIP -eq "") {
                $privateIP = $ipConfig.PrivateIpAddress
                Write-Host "    Private IP: $privateIP" -ForegroundColor DarkGray
            }

            # ── Public IP ─────────────────────────────────────
            # Only exists if a Public IP resource is linked
            if ($ipConfig.PublicIpAddress -and $ipConfig.PublicIpAddress.Id) {

                $pipId    = $ipConfig.PublicIpAddress.Id
                $pipParts = $pipId -split "/"

                if ($pipParts.Count -lt 9) {
                    Write-Warning "    Unexpected Public IP ID format: $pipId"
                    continue
                }

                $pipRG   = $pipParts[4]
                $pipName = $pipParts[-1]

                try {
                    $pip = Get-AzPublicIpAddress `
                        -ResourceGroupName $pipRG `
                        -Name $pipName `
                        -ErrorAction Stop

                    if ($pip.IpAddress -and
                        $pip.IpAddress -ne "Not Assigned" -and
                        $pip.IpAddress -ne "") {
                        $publicIP = $pip.IpAddress
                        Write-Host "    Public IP: $publicIP" -ForegroundColor DarkGray
                    }
                } catch {
                    Write-Warning "    Failed to fetch Public IP $pipName : $($_.Exception.Message)"
                }
            }
        }
    }

    return @{ PrivateIP = $privateIP; PublicIP = $publicIP }
}

# ══════════════════════════════════════════════════════════════
# MAIN LOOP — iterate each VM name from the input CSV
# ══════════════════════════════════════════════════════════════
$counter = 0
foreach ($row in $vmNames) {

    $counter++
    $targetVM = $row.VMName.Trim()

    Write-Host ""
    Write-Host "[$counter/$($vmNames.Count)] Searching: $targetVM" -ForegroundColor Yellow
    Write-Host "------------------------------------------------------" -ForegroundColor DarkGray

    # ── Default result (NOT FOUND) ────────────────────────────
    $result = [PSCustomObject]@{
        VMName              = $targetVM
        Found               = "FALSE"
        Subscription        = ""
        SubscriptionId      = ""
        ResourceGroup       = ""
        Location            = ""
        OSType              = ""
        Status              = ""
        PrivateIP           = ""
        PublicIP            = ""
        Tag_ServiceClass    = ""
        Tag_CostCenter      = ""
        Tag_DR              = ""
        Tag_BusinessUnit    = ""
        Tag_ApplicationName = ""
        Tag_Owner           = ""
    }

    $vmFound = $false

    # ── Search across all subscriptions ──────────────────────
    foreach ($sub in $subscriptions) {

        Write-Host "  Checking subscription: $($sub.Name)" -ForegroundColor DarkGray

        # Switch subscription context
        try {
            Set-AzContext -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null
        } catch {
            Write-Warning "  Cannot switch to subscription $($sub.Name): $($_.Exception.Message)"
            continue
        }

        # ── Fetch VM with -Status ─────────────────────────────
        # -Status is REQUIRED to:
        #   1. Get PowerState (running/deallocated)
        #   2. Populate Statuses array
        #   3. Ensure OsType is returned for deallocated VMs
        $vm = $null
        try {
            $vm = Get-AzVM `
                -Name $targetVM `
                -Status `
                -ErrorAction SilentlyContinue
        } catch {
            # VM not found in this subscription — try next
            continue
        }

        if (-not $vm) { continue }

        # ── VM Found ──────────────────────────────────────────
        $vmFound = $true
        Write-Host "  FOUND in: $($sub.Name)" -ForegroundColor Green

        # Get OS Type
        Write-Host "  Getting OS Type..." -ForegroundColor DarkGray
        $osType = Get-OSType -VM $vm

        # Get Power State
        Write-Host "  Getting Power State..." -ForegroundColor DarkGray
        $powerState = Get-PowerState -VM $vm

        # Get IP Addresses
        Write-Host "  Getting IP Addresses..." -ForegroundColor DarkGray
        $ipInfo = Get-VMIpAddresses -VM $vm

        # Build result row
        $result = [PSCustomObject]@{
            VMName              = $targetVM
            Found               = "TRUE"
            Subscription        = $sub.Name
            SubscriptionId      = $sub.Id
            ResourceGroup       = $vm.ResourceGroupName
            Location            = $vm.Location
            OSType              = $osType
            Status              = $powerState
            PrivateIP           = $ipInfo.PrivateIP
            PublicIP            = $ipInfo.PublicIP
            Tag_ServiceClass    = Get-TagValue -Tags $vm.Tags -Key "ServiceClass"
            Tag_CostCenter      = Get-TagValue -Tags $vm.Tags -Key "CostCenter"
            Tag_DR              = Get-TagValue -Tags $vm.Tags -Key "DR"
            Tag_BusinessUnit    = Get-TagValue -Tags $vm.Tags -Key "BusinessUnit"
            Tag_ApplicationName = Get-TagValue -Tags $vm.Tags -Key "ApplicationName"
            Tag_Owner           = Get-TagValue -Tags $vm.Tags -Key "Owner"
        }

        Write-Host "  OS Type   : $osType"           -ForegroundColor Green
        Write-Host "  Status    : $powerState"        -ForegroundColor Green
        Write-Host "  PrivateIP : $($ipInfo.PrivateIP)" -ForegroundColor Green
        Write-Host "  PublicIP  : $($ipInfo.PublicIP)"  -ForegroundColor Green

        # Stop searching once found
        break
    }

    if (-not $vmFound) {
        Write-Host "  NOT FOUND in any subscription" -ForegroundColor Red
    }

    $results.Add($result)
}

# ── Export to CSV ─────────────────────────────────────────────
Write-Host ""
Write-Host "======================================================"  -ForegroundColor Cyan
Write-Host "Exporting results to: $OutputPath"                        -ForegroundColor Cyan

$results | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8

# ── Print summary ─────────────────────────────────────────────
$foundCount    = ($results | Where-Object { $_.Found -eq "TRUE"  }).Count
$notFoundCount = ($results | Where-Object { $_.Found -eq "FALSE" }).Count
$noIPCount     = ($results | Where-Object { $_.Found -eq "TRUE" -and $_.PrivateIP -eq "" }).Count
$noOSCount     = ($results | Where-Object { $_.Found -eq "TRUE" -and $_.OSType    -eq "" }).Count

Write-Host "======================================================"  -ForegroundColor Cyan
Write-Host "SUMMARY"                                                   -ForegroundColor Cyan
Write-Host "======================================================"  -ForegroundColor Cyan
Write-Host "Total Processed     : $($vmNames.Count)"                  -ForegroundColor White
Write-Host "Found               : $foundCount"                         -ForegroundColor Green
Write-Host "Not Found           : $notFoundCount"                      -ForegroundColor Red
Write-Host "Missing Private IP  : $noIPCount"                          -ForegroundColor Yellow
Write-Host "Missing OS Type     : $noOSCount"                          -ForegroundColor Yellow
Write-Host "======================================================"  -ForegroundColor Cyan
Write-Host "Output saved to     : $OutputPath"                         -ForegroundColor Cyan
Write-Host "======================================================"  -ForegroundColor Cyan

# ── Print to terminal as table ────────────────────────────────
$results | Format-Table `
    VMName, Found, Subscription, OSType, Status, PrivateIP, PublicIP `
    -AutoSize

# ── Return results object (useful if dot-sourced) ─────────────
return $results