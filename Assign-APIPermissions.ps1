<#
.SYNOPSIS
    Assigns Microsoft Graph API permissions and Azure RBAC roles to a service principal.
.DESCRIPTION
    Finds a service principal by display name, assigns Microsoft Graph application permissions,
    and also assigns an Azure RBAC role (e.g., Reader). Admin consent for Graph permissions
    must be granted separately.
.PARAMETER ServicePrincipalDisplayName
    The display name of the service principal you want to configure.
.PARAMETER SubscriptionId
    The subscription ID where the RBAC role should be assigned.
.EXAMPLE
    .\Assign-APIPermissions.ps1 -ServicePrincipalDisplayName "Allen-AzGovViz" -SubscriptionId "xxxxxxxx-xxxx-xxxx-xxxx-xxxxxxxxxxxx"
#>

param(
    [Parameter(Mandatory = $true)]
    [string]$ServicePrincipalDisplayName,

    [Parameter(Mandatory = $true)]
    [ValidatePattern("^[0-9a-fA-F-]{36}$")]
    [string]$SubscriptionId
)

# Connect to Microsoft Graph
$scriptScopes = "AppRoleAssignment.ReadWrite.All", "Application.Read.All"
Connect-MgGraph -Scopes $scriptScopes

Write-Host "Connected to Microsoft Graph. Searching for service principal '$ServicePrincipalDisplayName'..."

# 1. Get the target service principal
$targetSp = Get-MgServicePrincipal -Filter "displayName eq '$ServicePrincipalDisplayName'"
if (-not $targetSp) {
    Write-Error "Service principal with display name '$ServicePrincipalDisplayName' not found."
    Disconnect-MgGraph
    return
}
Write-Host "Found service principal: $($targetSp.DisplayName) (ObjectId: $($targetSp.Id))" -ForegroundColor Green

# 2. Assign Microsoft Graph permissions
$graphSpId = "00000003-0000-0000-c000-000000000000"
$graphSp = Get-MgServicePrincipal -Filter "appId eq '$graphSpId'"

$permissionsToGrant = @(
    @{ Name = "User.Read.All"; AppRoleId = "df021288-bdef-4463-88db-98f22de89214" },
    @{ Name = "Group.Read.All"; AppRoleId = "5b567255-7703-4780-807c-7be8301ae99b" },
    @{ Name = "Application.Read.All"; AppRoleId = "9a5d68dd-52b0-4cc2-bd40-abcf44ac3a30" }
)

$graphAssignedCount = 0
$graphSkippedCount = 0

foreach ($perm in $permissionsToGrant) {
    Write-Host "Processing Graph permission: $($perm.Name)..."
    try {
        $existing = Get-MgServicePrincipalAppRoleAssignedTo -ServicePrincipalId $targetSp.Id |
                    Where-Object { $_.AppRoleId -eq $perm.AppRoleId -and $_.ResourceId -eq $graphSp.Id }
        if ($existing) {
            Write-Host "  ✓ $($perm.Name) already assigned." -ForegroundColor Green
            $graphSkippedCount++
        } else {
            New-MgServicePrincipalAppRoleAssignment -ServicePrincipalId $targetSp.Id `
                -PrincipalId $targetSp.Id `
                -ResourceId $graphSp.Id `
                -AppRoleId $perm.AppRoleId
            Write-Host "  ✓ Successfully assigned $($perm.Name)" -ForegroundColor Green
            $graphAssignedCount++
        }
    } catch {
        Write-Host "  ✗ Error assigning $($perm.Name): $($_.Exception.Message)" -ForegroundColor Red
    }
}

# 3. Assign Azure RBAC role (Reader) at subscription scope
Write-Host "`nChecking Azure RBAC role 'Reader' at subscription scope..."
$rbacAssignedCount = 0
$rbacSkippedCount = 0

$scope = "/subscriptions/$SubscriptionId"

$existingRole = Get-AzRoleAssignment -ObjectId $targetSp.Id -Scope $scope -ErrorAction SilentlyContinue |
                Where-Object { $_.RoleDefinitionName -eq "Reader" }

if ($existingRole) {
    Write-Host "  ✓ Reader role already assigned at subscription scope." -ForegroundColor Green
    $rbacSkippedCount++
} else {
    New-AzRoleAssignment -ObjectId $targetSp.Id -RoleDefinitionName "Reader" -Scope $scope
    Write-Host "  ✓ Successfully assigned Reader role." -ForegroundColor Green
    $rbacAssignedCount++
}

# 4. Summary
Write-Host "`n--- Assignment Summary ---"
Write-Host "Graph permissions successfully assigned: $graphAssignedCount"
Write-Host "Graph permissions already existed: $graphSkippedCount"
Write-Host "RBAC roles successfully assigned: $rbacAssignedCount"
Write-Host "RBAC roles already existed: $rbacSkippedCount"
Write-Host "Total Graph permissions configured: $($permissionsToGrant.Count)"
Write-Host "Total RBAC roles checked: 1"

Write-Host "`nAll assignments complete."
Disconnect-MgGraph
