@{
    # Lowest Microsoft Graph module version accepted. A higher installed version
    # is used when every Graph module has it (they must all be the same version).
    TargetGraphVersion = '2.33.0'

    # Highest Microsoft Graph module version used. Graph 2.40/2.41 fail at sign-in with
    # "Method 'RefreshCacheAsync' in type ...InMemoryTokenCacheOptions ... does not have an
    # implementation" (github.com/microsoftgraph/msgraph-sdk-powershell/issues/3816; 2.39 and
    # lower work). Raise this when Microsoft has fixed it.
    MaxGraphVersion = '2.39.99'

    # Highest Microsoft Graph module version in Windows PowerShell 5.1. Graph 2.34 and later fail
    # to import there ("Method 'GetTokenAsync' ... does not have an implementation",
    # github.com/microsoftgraph/msgraph-sdk-powershell/issues/3479); PowerShell 7 is not affected.
    MaxGraphVersionDesktop = '2.33.0'

    # App registration expiry warning limit (days)
    AppRegExpiryLimit = 30

    # "Used within X days" window for app / enterprise-app sign-in activity
    AppUsageDays = 30

    # Modules imported by the script
    RequiredModules = @(
        'ImportExcel'
        'Microsoft.Graph.Identity.DirectoryManagement'
        'Microsoft.Graph.Groups'
        'Microsoft.Graph.Users'
        'Microsoft.Graph.Applications'
        'Microsoft.Graph.Identity.SignIns'
        'Microsoft.Graph.Identity.Governance'
        'Microsoft.Graph.Authentication'
        'Microsoft.Graph.Reports'
        'Microsoft.Graph.Beta.Reports'
    )

    # Graph scopes requested at connect
    Scopes = @(
        'AccessReview.Read.All'
        'Application.Read.All'
        'AuditLog.Read.All'
        'DelegatedAdminRelationship.Read.All'
        'DelegatedPermissionGrant.Read.All'
        'Device.Read.All'
        'DeviceManagementConfiguration.Read.All'
        'DeviceManagementManagedDevices.Read.All'
        'Directory.Read.All'
        'Domain.Read.All'
        'Group.Read.All'
        'Organization.Read.All'
        'Policy.Read.All'
        'Reports.Read.All'
        'RoleManagementPolicy.Read.Directory'
        'RoleManagement.Read.Directory'
        'User.Read.All'
        'UserAuthenticationMethod.Read.All'
    )
}
