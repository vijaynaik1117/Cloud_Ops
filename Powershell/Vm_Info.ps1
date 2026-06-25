<#
Fetch VM details (name,list) across all subscriptions, include all tags (expanded) and IPs.
Input Excel must contain column named exactly: VMName
Outputs an Excel file with VM metadata + Tag_<key> columns.
#>

# Requires ImportExcel, Az, Az.ResourceGraph


# ---------- Config ----------
$InputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\vm_list.xlsx"   # <-- change to your file path
$OutputFile = "C:\Users\NaikVija\Scripts\Cloud_Ops\Powershell\VM_Details_With_Tags_$(Get-Date -Format yyyyMMdd_HHmmss).xlsx"
$TimeOutSeconds = 30

# ---------- Read Excel ----------
if (-not (Test-Path $InputFile)) {
    Write-Error "Input file not found: $InputFile"
    exit 1
}

$vmList = Import-Excel -Path $InputFile

if ($vmList.Count -eq 0) {
    Write-Error "Input Excel is empty"
    exit 1
}

if (-not ($vmList | Get-Member -Name VMName -MemberType NoteProperty)) {
    Write-Error "Excel must contain a column named 'VMName' (case-sensitive)."
    exit 1
}

# ---------- Login ----------
Write-Host "Signing in to Azure..."
Connect-AzAccount | Out-Null

# ---------- Helper: resolve tags (VM-level first, fallback to RG) ----------
function Resolve-AllTags {
    param($rgName, $vmResource)
    # $vmResource is object from ARM (Search-AzGraph row) or Get-AzVM
    # try multiple locations
    if ($vmResource -and $vmResource.tags -and $vmResource.tags.Keys.Count -gt 0) { return $vmResource.tags }
    if ($vmResource -and $vmResource.Properties -and $vmResource.Properties.tags -and $vmResource.Properties.tags.Keys.Count -gt 0) { return $vmResource.Properties.tags }
    if ($vmResource -and $vmResource.vmTags1 -and $vmResource.vmTags1.Keys.Count -gt 0) { return $vmResource.vmTags1 }
    if ($vmResource -and $vmResource.vmTags2 -and $vmResource.vmTags2.Keys.Count -gt 0) { return $vmResource.vmTags2 }
    if ($vmResource -and $vmResource.vmTags3 -and $vmResource.vmTags3.Keys.Count -gt 0) { return $vmResource.vmTags3 }

    # Fallback: resource group tags
    try {
        $rg = Get-AzResourceGroup -Name $rgName -ErrorAction SilentlyContinue
        if ($rg -and $rg.Tags -and $rg.Tags.Keys.Count -gt 0) { return $rg.Tags }
    } catch { }

    return @{}
}

# ---------- Search & collect ----------
$raw = @()

foreach ($row in $vmList) {
    $vmName = $row.VMName
    if ([string]::IsNullOrWhiteSpace($vmName)) { continue }
    $vmName = $vmName.Trim()
    Write-Host "Searching: $vmName" -ForegroundColor Cyan

    # Query Resource Graph for VM (returns quick cross-subscription results)
    $kql = @"
Resources
| where type =~ 'microsoft.compute/virtualmachines'
| where name =~ '$vmName'
| extend vmTags1 = tags, vmTags2 = properties.tags, vmTags3 = properties.extended.instanceView.tags
| project name, subscriptionId, resourceGroup, location, vmTags1, vmTags2, vmTags3, properties
"@

    $rgResults = Search-AzGraph -Query $kql -ErrorAction SilentlyContinue

    if (-not $rgResults -or $rgResults.Count -eq 0) {
        # Not found; record as not found
        $raw += [PSCustomObject]@{
            VMName        = $vmName
            Found         = $false
            Subscription  = ""
            SubscriptionId= ""
            ResourceGroup = ""
            Location      = ""
            OSType        = ""
            Status        = ""
            PrivateIP     = ""
            PublicIP      = ""
            TagsHash      = @{}
            VMResourceId  = ""
        }
        Write-Warning "VM not found in Resource Graph: $vmName"
        continue
    }

    foreach ($r in $rgResults) {
        # Build resourceId for VM if needed
        $vmResourceId = "/subscriptions/$($r.subscriptionId)/resourceGroups/$($r.resourceGroup)/providers/Microsoft.Compute/virtualMachines/$($r.name)"

        # Switch context to the subscription to fetch runtime details (NICs etc.)
        Set-AzContext -SubscriptionId $r.subscriptionId -ErrorAction SilentlyContinue | Out-Null

        # Try to get full VM object with status
        try {
            $vmFull = Get-AzVM -ResourceGroupName $r.resourceGroup -Name $r.name -Status -ErrorAction Stop
        } catch {
            # fallback to Get-AzResource if Get-AzVM fails
            try { $vmFull = Get-AzResource -ResourceId $vmResourceId -ExpandProperties -ErrorAction SilentlyContinue } catch { $vmFull = $null }
        }

        # Default values
        $osType = ""
        $powerState = ""
        $privateIp = ""
        $publicIp = ""
        $tagsHash = @{}

        # Resolve tags (try RG row data first if available)
        $tagsHash = Resolve-AllTags -rgName $r.resourceGroup -vmResource $r

        # If vmFull contains better tags or OS
        if ($vmFull) {
            # tags from Get-AzVM object
            if ($vmFull.Tags -and $vmFull.Tags.Keys.Count -gt 0) { $tagsHash = $vmFull.Tags }

            # OSType
            try { $osType = $vmFull.StorageProfile.OsDisk.OsType.ToString() } catch { $osType = "" }

            # PowerState
            try {
                $ps = $vmFull.Statuses | Where-Object { $_.Code -like "PowerState/*" } | Select-Object -First 1
                if ($ps) { $powerState = $ps.DisplayStatus }
            } catch { $powerState = "" }

            # NICs and IPs
            try {
                $nics = $vmFull.NetworkProfile.NetworkInterfaces
                if ($nics -and $nics.Count -gt 0) {
                    $nicId = $nics[0].Id
                    $nic = Get-AzNetworkInterface -ResourceId $nicId -ErrorAction Stop
                    if ($nic -and $nic.IpConfigurations.Count -gt 0) {
                        $privateIp = $nic.IpConfigurations[0].PrivateIpAddress
                        $pubRef = $nic.IpConfigurations[0].PublicIpAddress
                        if ($pubRef -and $pubRef.Id) {
                            try {
                                $pub = Get-AzPublicIpAddress -ResourceId $pubRef.Id -ErrorAction Stop
                                $publicIp = $pub.IpAddress
                            } catch {}
                        }
                    }
                }
            } catch {}
        } else {
            # If vmFull not available, try to read some properties from resource graph 'properties'
            try {
                if ($r.properties -and $r.properties.storageProfile -and $r.properties.storageProfile.osDisk -and $r.properties.storageProfile.osDisk.osType) {
                    $osType = $r.properties.storageProfile.osDisk.osType
                }
            } catch {}
        }

        $raw += [PSCustomObject]@{
            VMName        = $r.name
            Found         = $true
            Subscription  = (Get-AzSubscription -SubscriptionId $r.subscriptionId -ErrorAction SilentlyContinue).Name
            SubscriptionId= $r.subscriptionId
            ResourceGroup = $r.resourceGroup
            Location      = $r.location
            OSType        = $osType
            Status        = $powerState
            PrivateIP     = $privateIp
            PublicIP      = $publicIp
            TagsHash      = $tagsHash
            VMResourceId  = $vmResourceId
        }
    }
}

# ---------- Expand all unique tag keys ----------
$allKeys = $raw.TagsHash | Where-Object { $_ -and $_.Keys } | ForEach-Object { $_.Keys } | Select-Object -Unique

# Build final objects with dynamic Tag_<key> columns
$final = foreach ($item in $raw) {
    $base = [ordered]@{
        VMName        = $item.VMName
        Found         = $item.Found
        Subscription  = $item.Subscription
        SubscriptionId= $item.SubscriptionId
        ResourceGroup = $item.ResourceGroup
        Location      = $item.Location
        OSType        = $item.OSType
        Status        = $item.Status
        PrivateIP     = $item.PrivateIP
        PublicIP      = $item.PublicIP
    }

    foreach ($k in $allKeys) {
        $colName = "Tag_$k"
        $val = ""
        if ($item.TagsHash -and $item.TagsHash.ContainsKey($k)) { $val = $item.TagsHash[$k] }
        $base[$colName] = $val
    }

    [PSCustomObject]$base
}

# Export
$final | Export-Excel -Path $OutputFile -AutoSize -FreezeTopRow -BoldTopRow

Write-Host "`nReport saved to: $OutputFile" -ForegroundColor Green



