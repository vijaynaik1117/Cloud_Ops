Install-Module Az -Scope CurrentUser
Import-Module Az
Connect-AzAccount
Get-AzRoleAssignment -SignInName "adm-sathish.parla@shvenergy.com" | 
Where-Object { $_.Scope -like "/subscriptions/*" } |
Select-Object DisplayName, RoleDefinitionName, Scope
