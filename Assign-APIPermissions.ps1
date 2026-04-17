
<#
.SYNOPSIS
    Assigns API permissions to a service principal without granting admin consent.
.DESCRIPTION
    This script finds a service principal by its display name and assigns the specified
    Microsoft Graph application permissions (User.Read.All, Group.Read.All,
    Application.Read.All, PrivilegedAccess.Read.AzureResources).
    Admin consent is NOT granted - that must be done separately.
.PARAMETER ServicePrincipalDisplayName
    The display name of the service principal you want to configure.
.EXAMPLE
    .\Assign-APIPermissions.ps1 -ServicePrincipalDisplayName "Your App Name"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ServicePrincipalDisplayName
)

# Required permissions for the script itself to run
$scriptScopes = "AppRoleAssignment.ReadWrite.All", "Application.Read.All"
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

# 2. Get the Microsoft Graph service principal (the API you're giving permissions to)
$graphSpId = "00000003-0000-0000-c000-000000000000"
$graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphSpId'"
if (-not $graphSp) {
    Write-Error "Microsoft Graph service principal not found."
    Disconnect-MgGraph
    return
}
Write-Host "Found Microsoft Graph service principal." -ForegroundColor Green

# 3. Define the permissions you want to grant
# Mapping of permission names to their AppRole IDs (for application permissions)
$permissionsToGrant = @(
    @{ Name = "User.Read.All"; AppRoleId = "df021288-bdef-4463-88db-98f22de89214" },
    @{ Name = "Group.Read.All"; AppRoleId = "5b567255-7703-4780-807c-7be8301ae99b" },
    @{ Name = "Application.Read.All"; AppRoleId = "9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30" },
    @{ Name = "PrivilegedAccess.Read.AzureResources"; AppRoleId = "824cb481-9afb-4c0e-aae3-6e6b0dc1b42f" }
)

# 4. Assign each permission to the service principal
Write-Host "`n--- Assigning API Permissions ---"
$assignedCount = 0
$skippedCount = 0

foreach ($perm in $permissionsToGrant) {
    Write-Host "Processing permission: $($perm.Name) (AppRoleId: $($perm.AppRoleId))..."

    # Check if the assignment already exists to avoid duplicate errors
    $existingAssignments = Get-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $targetSp.Id | 
                            Where-Object { $_.AppRoleId -eq $perm.AppRoleId -and $_.ResourceId -eq $graphSp.Id }
    
    if ($existingAssignments) {
        Write-Host "  ✓ Permission already assigned." -ForegroundColor Yellow
        $skippedCount++
    } else {
        try {
            $appRoleAssignmentParams = @{
                ServicePrincipalId = $targetSp.Id
                PrincipalId = $targetSp.Id
                ResourceId = $graphSp.Id
                AppRoleId = $perm.AppRoleId
            }
            
            New-MgServicePrincipalAppRoleAssignment @appRoleAssignmentParams -ErrorAction Stop
            Write-Host "  ✓ Successfully assigned." -ForegroundColor Green
            $assignedCount++
        }
        catch {
            Write-Host "  ✗ Error assigning permission: $($_.Exception.Message)" -ForegroundColor Red
        }
    }
}

# 5. Summary
Write-Host "`n--- Assignment Summary ---"
Write-Host "Successfully assigned: $assignedCount"
Write-Host "Already existed: $skippedCount"
Write-Host "Total permissions configured: $($permissionsToGrant.Count)"

# 6. Display current permissions
Write-Host "`n--- Current Permissions for $ServicePrincipalDisplayName ---"
$currentAssignments = Get-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $targetSp.Id | 
                       Where-Object { $_.ResourceId -eq $graphSp.Id }

if ($currentAssignments.Count -eq 0) {
    Write-Host "No permissions currently assigned." -ForegroundColor Yellow
} else {
    foreach ($assignment in $currentAssignments) {
        $permissionInfo = $permissionsToGrant | Where-Object { $_.AppRoleId -eq $assignment.AppRoleId }
        if ($permissionInfo) {
            Write-Host "- $($permissionInfo.Name) (AppRoleId: $($assignment.AppRoleId))"
        } else {
            Write-Host "- Unknown permission (AppRoleId: $($assignment.AppRoleId))"
        }
    }
}

Write-Host "`nNOTE: Permissions have been assigned but NOT yet consented."
Write-Host "Run Grant-AdminConsent.ps1 separately to grant admin consent for these permissions."

Write-Host "`nDisconnecting from Microsoft Graph..."
Disconnect-MgGraph