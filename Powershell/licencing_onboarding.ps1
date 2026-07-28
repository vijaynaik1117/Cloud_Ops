$vm = Get-AzVM -ResourceGroupName "rg-gwc-tr-ig-p-sapextpor" -Name "TR-IG-P-AP027"

$vm.LicenseType = "Windows_Server"

Update-AzVM `
    -ResourceGroupName "rg-gwc-tr-ig-p-sapextpor" `
    -VM $vm