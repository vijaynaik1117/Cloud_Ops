<#
.SYNOPSIS
    Retrieves Publisher, Offer, and SKU for VMs that failed patch operations.
.DESCRIPTION
    This script reads the VM_PatchUpdate_*.csv file, filters for FAILED VMs,
    and retrieves the image reference details (Publisher, Offer, SKU) from Azure.
.NOTES
    Prerequisites:
    - Azure PowerShell module (Az module) installed
    - Logged into Azure (Connect-AzAccount)
    - The script will handle multiple subscriptions automatically
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$CsvFilePath,
    
    [Parameter(Mandatory = $false)]
    [string]$OutputFilePath = ".\failed_vm_image_details.csv"
)

# Function to get VM image details
function Get-VMImageDetails {
    param(
        [string]$SubscriptionId,
        [string]$ResourceGroup,
        [string]$VMName
    )
    
    try {
        # Set context to the correct subscription
        Set-AzContext -SubscriptionId $SubscriptionId -ErrorAction Stop | Out-Null
        
        # Get the VM object
        $vm = Get-AzVM -ResourceGroupName $ResourceGroup -Name $VMName -ErrorAction Stop
        
        # Extract image reference details
        $imageRef = $vm.StorageProfile.ImageReference
        
        # Initialize variables
        $publisher = $null
        $offer = $null
        $sku = $null
        $version = $null
        $exactVersion = $null
        $imageType = "Marketplace"
        
        # Check if it's a marketplace image or a custom/specialized image
        if ($imageRef.Id) {
            # This is a custom image or shared image gallery image
            $imageType = "Custom/Shared Gallery"
            $publisher = "N/A (Custom Image)"
            $offer = "N/A (Custom Image)"
            $sku = "N/A (Custom Image)"
            $version = "N/A"
            
            # Try to parse the resource ID for more details
            if ($imageRef.Id -match "images/([^/]+)/versions/([^/]+)$") {
                $offer = $matches[1]
                $version = $matches[2]
            }
        } else {
            # Marketplace image
            $publisher = $imageRef.Publisher
            $offer = $imageRef.Offer
            $sku = $imageRef.Sku
            $version = $imageRef.Version
            
            # Get the exact version if available
            if ($version -eq "latest") {
                try {
                    $availableVersions = Get-AzVMImage -Location $vm.Location -PublisherName $publisher -Offer $offer -Skus $sku
                    if ($availableVersions) {
                        $exactVersion = ($availableVersions | Sort-Object Version -Descending | Select-Object -First 1).Version
                    }
                } catch {
                    $exactVersion = "Unable to retrieve"
                }
            } else {
                $exactVersion = $version
            }
        }
        
        # Also check if it's a specialized/generalized VM
        $vmState = "Normal"
        if ($vm.OSProfile.WindowsConfiguration -or $vm.OSProfile.LinuxConfiguration) {
            # Check for generalization - if the VM is generalized, it might have issues
        }
        
        return [PSCustomObject]@{
            VMName = $VMName
            SubscriptionId = $SubscriptionId
            ResourceGroup = $ResourceGroup
            Publisher = $publisher
            Offer = $offer
            SKU = $sku
            Version = $version
            ExactVersion = $exactVersion
            ImageType = $imageType
            Location = $vm.Location
            VMSize = $vm.HardwareProfile.VmSize
            OSType = if ($vm.StorageProfile.OsDisk.OsType) { $vm.StorageProfile.OsDisk.OsType } else { "Unknown" }
            VMStatus = if ($vm.ProvisioningState) { $vm.ProvisioningState } else { "Unknown" }
        }
        
    } catch {
        Write-Warning "Failed to retrieve details for VM '$VMName' in subscription '$SubscriptionId'"
        Write-Warning "Error: $($_.Exception.Message)"
        
        return [PSCustomObject]@{
            VMName = $VMName
            SubscriptionId = $SubscriptionId
            ResourceGroup = $ResourceGroup
            Publisher = "ERROR"
            Offer = "ERROR"
            SKU = "ERROR"
            Version = "ERROR"
            ExactVersion = "ERROR"
            ImageType = "ERROR"
            Location = "ERROR"
            VMSize = "ERROR"
            OSType = "ERROR"
            VMStatus = "ERROR"
        }
    }
}

# Main script execution
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Failed VM Image Details Retrieval" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host ""

# Validate CSV file exists
if (-not (Test-Path $CsvFilePath)) {
    Write-Error "CSV file not found: $CsvFilePath"
    exit 1
}

# Read the CSV file
Write-Host "Reading CSV file: $CsvFilePath" -ForegroundColor Yellow
$csvData = Import-Csv $CsvFilePath

# Validate required columns
$requiredColumns = @("VMName", "SubscriptionName", "ResourceGroup", "Status")
$missingColumns = $requiredColumns | Where-Object { $_ -notin $csvData[0].PSObject.Properties.Name }

if ($missingColumns) {
    Write-Error "CSV file missing required columns: $($missingColumns -join ', ')"
    exit 1
}

# Filter for FAILED VMs (excluding those with specific non-image errors)
$failedVMs = $csvData | Where-Object { 
    $_.Status -eq "FAILED" -and 
    $_.Reason -notmatch "ResourceNotFound" -and
    $_.Reason -notmatch "VM is generalized" -and
    $_.Reason -notmatch "Not a Windows VM"
}

if ($failedVMs.Count -eq 0) {
    Write-Host "No image-related FAILED VMs found. Exiting." -ForegroundColor Green
    exit 0
}

Write-Host "Found $($failedVMs.Count) VM(s) with image-related failures." -ForegroundColor Yellow
Write-Host ""

# Get list of unique subscriptions to check authentication
$subscriptions = $failedVMs | Select-Object -ExpandProperty SubscriptionName -Unique
Write-Host "Subscriptions to process: $($subscriptions -join ', ')" -ForegroundColor Gray
Write-Host ""

# Process each failed VM
$results = @()
$count = 0
$total = $failedVMs.Count

foreach ($vm in $failedVMs) {
    $count++
    Write-Host "[$count/$total] Processing VM: $($vm.VMName)" -ForegroundColor Cyan
    Write-Host "  Subscription: $($vm.SubscriptionName)" -ForegroundColor Gray
    Write-Host "  Resource Group: $($vm.ResourceGroup)" -ForegroundColor Gray
    
    $result = Get-VMImageDetails -SubscriptionId $vm.SubscriptionName -ResourceGroup $vm.ResourceGroup -VMName $vm.VMName
    $results += $result
    
    # Display the image details
    Write-Host "  Publisher: $($result.Publisher)" -ForegroundColor Yellow
    Write-Host "  Offer: $($result.Offer)" -ForegroundColor Yellow
    Write-Host "  SKU: $($result.SKU)" -ForegroundColor Yellow
    Write-Host "  Image Type: $($result.ImageType)" -ForegroundColor Yellow
    Write-Host "  OS Type: $($result.OSType)" -ForegroundColor Yellow
    Write-Host "  VM Size: $($result.VMSize)" -ForegroundColor Yellow
    Write-Host ""
}

# Export results to CSV
Write-Host "Exporting results to: $OutputFilePath" -ForegroundColor Yellow
$results | Export-Csv -Path $OutputFilePath -NoTypeInformation -Encoding UTF8

# Display summary
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Summary" -ForegroundColor Cyan
Write-Host "========================================" -ForegroundColor Cyan
Write-Host "Total failed VMs processed: $total" -ForegroundColor White

$successCount = ($results | Where-Object { $_.Publisher -ne "ERROR" }).Count
$errorCount = ($results | Where-Object { $_.Publisher -eq "ERROR" }).Count

Write-Host "Successfully retrieved details: $successCount" -ForegroundColor Green
Write-Host "Failed to retrieve details: $errorCount" -ForegroundColor Red
Write-Host ""
Write-Host "Output file saved to: $OutputFilePath" -ForegroundColor Yellow

# Optional: Show summary of image types
Write-Host ""
Write-Host "Image Type Summary:" -ForegroundColor Cyan
$results | Group-Object ImageType | Select-Object Name, Count | Format-Table -AutoSize

# Optional: Show summary of publishers
Write-Host "Publisher Summary (Top 10):" -ForegroundColor Cyan
$results | Where-Object { $.Publisher -ne "ERROR" -and $.Publisher -ne "N/A (Custom Image)" } | 
    Group-Object Publisher | Sort-Object Count -Descending | Select-Object -First 10 | 
    Format-Table Name, Count -AutoSize