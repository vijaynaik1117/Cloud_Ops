# -------- LOGIN --------
Connect-AzAccount

# -------- OUTPUT --------
$OutputFile = "C:\Temp\CloudShell_Provider_Status.csv"
$results = @()

# -------- GET ALL SUBSCRIPTIONS --------
$subscriptions = Get-AzSubscription

foreach ($sub in $subscriptions) {

    Write-Host "`n🔵 Processing Subscription: $($sub.Name)" -ForegroundColor Cyan

    try {
        # Set context
        Set-AzContext -SubscriptionId $sub.Id -ErrorAction Stop | Out-Null

        # Get provider
        $provider = Get-AzResourceProvider -ProviderNamespace "Microsoft.CloudShell"

        $status = $provider.RegistrationState

        Write-Host "Status: $status"

        # Register if not registered
        if ($status -ne "Registered") {
            Write-Host "⚠ Registering Microsoft.CloudShell..." -ForegroundColor Yellow

            Register-AzResourceProvider -ProviderNamespace "Microsoft.CloudShell"

            $status = "Registering"
        }

        # Save result
        $results += [PSCustomObject]@{
            SubscriptionName = $sub.Name
            SubscriptionId   = $sub.Id
            Provider         = "Microsoft.CloudShell"
            Status           = $status
        }
    }
    catch {
        Write-Host "❌ Error in subscription: $($sub.Name)" -ForegroundColor Red

        $results += [PSCustomObject]@{
            SubscriptionName = $sub.Name
            SubscriptionId   = $sub.Id
            Provider         = "Microsoft.CloudShell"
            Status           = "Error"
            Error            = $_.Exception.Message
        }
    }
}

# -------- EXPORT REPORT --------
$results | Export-Csv -Path $OutputFile -NoTypeInformation

Write-Host "`n✅ Report generated: $OutputFile" -ForegroundColor Green