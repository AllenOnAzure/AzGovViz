<#
.SYNOPSIS
    Grants admin consent for API permissions already assigned to a service principal.
.DESCRIPTION
    This script finds a service principal by its display name and generates an admin consent URL.
    It also displays the permissions that are currently assigned but may not have consent.
    Admin consent must be granted by a user with appropriate administrative privileges.
.PARAMETER ServicePrincipalDisplayName
    The display name of the service principal you want to grant consent for.
.PARAMETER OpenBrowser
    Switch to automatically open the admin consent URL in your default browser.
.EXAMPLE
    .\Grant-AdminConsent.ps1 -ServicePrincipalDisplayName "Your App Name"
.EXAMPLE
    .\Grant-AdminConsent.ps1 -ServicePrincipalDisplayName "Your App Name" -OpenBrowser
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ServicePrincipalDisplayName,
    
    [switch]$OpenBrowser
)

# Required permissions for the script itself to run (read-only needed for verification)
$scriptScopes = "Application.Read.All"
Connect-MgGraph -Scopes $scriptScopes

Write-Host "Connected to Microsoft Graph. Searching for service principal '$ServicePrincipalDisplayName'..."

# 1. Get the target service principal (your application)
$targetSp = Get-MgServicePrincipal -Filter "displayName eq '$ServicePrincipalDisplayName'"
if (-not $targetSp) {
    Write-Error "Service principal with display name '$ServicePrincipalDisplayName' not found."
    Write-Host "Please check the display name and try again."
    Disconnect-MgGraph
    return
}
Write-Host "Found service principal: $($targetSp.DisplayName) (Id: $($targetSp.Id))" -ForegroundColor Green
Write-Host "Application (Client) ID: $($targetSp.AppId)" -ForegroundColor Cyan

# 2. Get the Microsoft Graph service principal
$graphSpId = "00000003-0000-0000-c000-000000000000"
$graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphSpId'"
if (-not $graphSp) {
    Write-Error "Microsoft Graph service principal not found."
    Disconnect-MgGraph
    return
}

# 3. Check what permissions are currently assigned
Write-Host "`n--- Currently Assigned Permissions ---"
$assignedPermissions = Get-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $targetSp.Id | 
                        Where-Object { $_.ResourceId -eq $graphSp.Id }

if ($assignedPermissions.Count -eq 0) {
    Write-Host "No Microsoft Graph permissions are currently assigned to this service principal." -ForegroundColor Yellow
    Write-Host "Please run Assign-APIPermissions.ps1 first to assign permissions before granting consent."
    Disconnect-MgGraph
    return
}

# Common permission names mapping (for display purposes)
$permissionNames = @{
    "df021288-bdef-4463-88db-98f22de89214" = "User.Read.All"
    "5b567255-7703-4780-807c-7be8301ae99b" = "Group.Read.All"
    "9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30" = "Application.Read.All"
    "824cb481-9afb-4c0e-aae3-6e6b0dc1b42f" = "PrivilegedAccess.Read.AzureResources"
}

Write-Host "The following Microsoft Graph application permissions are assigned:"
foreach ($perm in $assignedPermissions) {
    $permName = $permissionNames[$perm.AppRoleId]
    if ($permName) {
        Write-Host "- $permName (AppRoleId: $($perm.AppRoleId))"
    } else {
        Write-Host "- Unknown permission (AppRoleId: $($perm.AppRoleId))"
    }
}

# 4. Generate admin consent URL
$tenantId = (Get-MgContext).TenantId
$clientId = $targetSp.AppId

$adminConsentUrl = "https://login.microsoftonline.com/$tenantId/adminconsent?client_id=$clientId"

Write-Host "`n--- Admin Consent Instructions ---"
Write-Host "The following permissions will be consented to:" -ForegroundColor Yellow
foreach ($perm in $assignedPermissions) {
    $permName = $permissionNames[$perm.AppRoleId]
    if ($permName) {
        Write-Host "- $permName" -ForegroundColor Yellow
    }
}

Write-Host "`nIMPORTANT NOTES:"
Write-Host "1. You must sign in with an account that has one of these roles:"
Write-Host "   - Global Administrator"
Write-Host "   - Privileged Role Administrator"
Write-Host "   - Application Administrator"
Write-Host "   - Cloud Application Administrator"
Write-Host "`n2. This will grant tenant-wide admin consent for the application."
Write-Host "3. After consent is granted, the permissions will be active."

Write-Host "`nAdmin Consent URL:" -ForegroundColor Cyan
Write-Host $adminConsentUrl -ForegroundColor White

if ($OpenBrowser) {
    Write-Host "`nOpening URL in your default browser..."
    Start-Process $adminConsentUrl
    Write-Host "Please complete the consent process in your browser."
} else {
    Write-Host "`nTo grant consent:"
    Write-Host "1. Copy the URL above"
    Write-Host "2. Open it in a browser where you're signed in as an administrator"
    Write-Host "3. Accept the consent prompt"
    Write-Host "`nOr run the script again with -OpenBrowser switch to open automatically:"
    Write-Host "Grant-AdminConsent.ps1 -ServicePrincipalDisplayName `"$ServicePrincipalDisplayName`" -OpenBrowser"
}

Write-Host "`nAfter granting consent, you can verify the status in:"
Write-Host "Microsoft Entra admin center > Enterprise applications > $ServicePrincipalDisplayName > Permissions"
Write-Host "The permissions should show as 'Granted for <your tenant name>'"

Write-Host "`nDisconnecting from Microsoft Graph..."
Disconnect-MgGraph