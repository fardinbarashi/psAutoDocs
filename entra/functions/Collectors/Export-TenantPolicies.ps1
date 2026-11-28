# Autodoc v1.0
function Export-TenantPolicies {
    <#
        Tenant-wide settings and per-user facts the "Entra ID recommendations"
        checks need. Read-only (GET only). Writes three datasets:

          TenantPolicies           one JSON object with every setting below
                                   (CSV / Excel: one row per setting)
          UserSignInActivity       per user: type, enabled, created, last
                                   sign-in, password policy, synced or cloud
          UserRegistrationDetails  per user: MFA / SSPR / passwordless
                                   registration and methods (Entra ID P1)

        Settings in TenantPolicies:
          Organization              licence (P1/P2), sync on/off, last sync
          AuthorizationPolicy       guest access, guest invites, user consent,
                                    what users may create (apps, groups, tenants)
          SecurityDefaults          on/off
          AuthenticationMethods     state per method, registration campaign,
                                    system-preferred MFA
          AdminConsentRequest       admin consent workflow
          DeviceRegistration        who may join devices, MFA to join, LAPS
          ActivityTimeout           idle session timeout for Microsoft 365 web
          GroupSettings             password protection, M365 group creation
          Branding                  company branding, "Stay signed in?" option
          Domains                   password expiry per domain
          Partners                  GDAP relationships and DAP contracts
          CrossTenantAccess         default inbound / outbound B2B settings
          ConditionalAccessFlows    per CA policy: targets, exclusions,
                                    authentication flows (device code), grant
                                    and session controls
          ConsentGrants             delegated grants given by users to apps from
                                    other tenants, with the publisher status
          AuthenticationStrengths   built-in and custom strengths (allowed methods)
          PimRoleSettings           per directory role: MFA / approval / justification
                                    on activation, max duration, permanent assignments
          AccessReviews             review definitions, guests / roles in scope
          Intune                    compliance policies, non-compliant, unencrypted
                                    and stale (90 days) managed devices
          RiskyUsers                open risky users - only read when the sign-in
                                    already holds IdentityRiskyUser.Read.All

        A setting that cannot be read (missing licence or permission) is listed
        under ReadErrors and its checks are skipped in the report.
        Requires Policy.Read.All, Directory.Read.All, AuditLog.Read.All,
        Organization.Read.All, DelegatedPermissionGrant.Read.All,
        DelegatedAdminRelationship.Read.All, RoleManagementPolicy.Read.Directory,
        AccessReview.Read.All, DeviceManagementConfiguration.Read.All and
        DeviceManagementManagedDevices.Read.All.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths
    )

    $Section = 'Tenant policies and settings'
    try {
        Write-Host "Start $Section" -ForegroundColor Yellow
        $errors = [System.Collections.Generic.List[object]]::new()
        $get = { param($uri, [switch]$All, $name) Invoke-AutodocGraphGet -Uri $uri -All:$All -Errors $errors -Name $name }
        $v1 = 'https://graph.microsoft.com/v1.0'
        $policies = [ordered]@{}

        # ---- organization: licence and sync ----
        Write-Host "Get organization..."
        $orgs = & $get "$v1/organization?`$select=id,displayName,onPremisesSyncEnabled,onPremisesLastSyncDateTime,assignedPlans" -All -name 'organization'
        $org = @($orgs | Where-Object { $_ })[0]
        if ($org) {
            $plans = @($org.assignedPlans | Where-Object { $_.capabilityStatus -eq 'Enabled' } | ForEach-Object { "$($_.servicePlanId)" })
            $policies.Organization = [ordered]@{
                TenantId                   = $org.id
                EntraIdP1                  = ($plans -contains '41781fb2-bc02-4b7c-bd55-b576c07bb09d')
                EntraIdP2                  = ($plans -contains 'eec0eb4f-6444-4f95-aba0-50c24d67f998')
                OnPremisesSyncEnabled      = [bool]$org.onPremisesSyncEnabled
                OnPremisesLastSyncDateTime = $org.onPremisesLastSyncDateTime
            }
        }

        # ---- authorization policy ----
        Write-Host "Get authorization policy..."
        $auth = & $get "$v1/policies/authorizationPolicy" -name 'authorizationPolicy'
        if ($auth -and $auth.value) { $auth = @($auth.value)[0] }
        if ($auth) {
            $d = $auth.defaultUserRolePermissions
            $policies.AuthorizationPolicy = [ordered]@{
                GuestUserRoleId                          = "$($auth.guestUserRoleId)"
                AllowInvitesFrom                         = "$($auth.allowInvitesFrom)"
                AllowEmailVerifiedUsersToJoinOrganization = [bool]$auth.allowEmailVerifiedUsersToJoinOrganization
                AllowedToSignUpEmailBasedSubscriptions   = [bool]$auth.allowedToSignUpEmailBasedSubscriptions
                AllowUserConsentForRiskyApps             = $auth.allowUserConsentForRiskyApps
                AllowedToCreateApps                      = [bool]$d.allowedToCreateApps
                AllowedToCreateSecurityGroups            = [bool]$d.allowedToCreateSecurityGroups
                AllowedToCreateTenants                   = [bool]$d.allowedToCreateTenants
                AllowedToReadOtherUsers                  = [bool]$d.allowedToReadOtherUsers
                AllowedToReadBitlockerKeysForOwnedDevice = [bool]$d.allowedToReadBitlockerKeysForOwnedDevice
                PermissionGrantPoliciesAssigned          = @($d.permissionGrantPoliciesAssigned | ForEach-Object { "$_" })
            }
        }

        # ---- security defaults ----
        Write-Host "Get security defaults..."
        $sd = & $get "$v1/policies/identitySecurityDefaultsEnforcementPolicy" -name 'securityDefaults'
        if ($sd) { $policies.SecurityDefaults = [ordered]@{ IsEnabled = [bool]$sd.isEnabled } }

        # ---- authentication methods policy ----
        Write-Host "Get authentication methods policy..."
        $amp = & $get "$v1/policies/authenticationMethodsPolicy" -name 'authenticationMethodsPolicy'
        if ($amp) {
            $methods = [ordered]@{}
            foreach ($m in @($amp.authenticationMethodConfigurations)) { $methods["$($m.id)"] = "$($m.state)" }
            $campaign = $amp.registrationEnforcement.authenticationMethodsRegistrationCampaign
            $ampBeta = & $get "https://graph.microsoft.com/beta/policies/authenticationMethodsPolicy" -name 'authenticationMethodsPolicy (beta)'
            $policies.AuthenticationMethods = [ordered]@{
                Methods                    = $methods
                RegistrationCampaign       = "$($campaign.state)"
                SystemPreferredMfa         = $(if ($ampBeta) { "$($ampBeta.systemCredentialPreferences.state)" } else { '' })
                PolicyMigrationState       = $(if ($ampBeta) { "$($ampBeta.policyMigrationState)" } else { '' })
            }
        }

        # ---- admin consent workflow ----
        Write-Host "Get admin consent request policy..."
        $acr = & $get "$v1/policies/adminConsentRequestPolicy" -name 'adminConsentRequestPolicy'
        if ($acr) { $policies.AdminConsentRequest = [ordered]@{ IsEnabled = [bool]$acr.isEnabled; Reviewers = @($acr.reviewers).Count } }

        # ---- device registration ----
        Write-Host "Get device registration policy..."
        $drp = & $get "$v1/policies/deviceRegistrationPolicy" -name 'deviceRegistrationPolicy'
        if (-not $drp) { $drp = & $get "https://graph.microsoft.com/beta/policies/deviceRegistrationPolicy" -name 'deviceRegistrationPolicy (beta)' }
        if ($drp) {
            $joinType = "$($drp.azureADJoin.allowedToJoin.'@odata.type')" -replace '^#microsoft\.graph\.', ''
            $policies.DeviceRegistration = [ordered]@{
                AllowedToJoin  = $(switch -Wildcard ($joinType) { 'all*' { 'All' } 'enumerated*' { 'Selected' } 'no*' { 'None' } default { $joinType } })
                MfaToJoin      = "$($drp.multiFactorAuthConfiguration)"
                UserDeviceQuota = $drp.userDeviceQuota
                LapsEnabled    = [bool]$drp.localAdminPassword.isEnabled
            }
        }

        # ---- idle session timeout (activity based timeout) ----
        Write-Host "Get activity based timeout policies..."
        $abt = & $get "$v1/policies/activityBasedTimeoutPolicies" -All -name 'activityBasedTimeoutPolicies'
        if ($null -ne $abt) {
            $timeout = ''
            foreach ($p in @($abt)) {
                foreach ($def in @($p.definition)) {
                    if ("$def" -match '"WebSessionIdleTimeout"\s*:\s*"([^"]+)"') { $timeout = $Matches[1] }
                }
            }
            $policies.ActivityTimeout = [ordered]@{ Policies = @($abt).Count; WebSessionIdleTimeout = $timeout }
        }

        # ---- group settings: password protection, M365 group creation, consent ----
        Write-Host "Get directory group settings..."
        $gs = & $get "$v1/groupSettings" -All -name 'groupSettings'
        if ($null -ne $gs) {
            $settings = [ordered]@{}
            foreach ($s in @($gs)) {
                $vals = [ordered]@{}
                foreach ($v in @($s.values)) { $vals["$($v.name)"] = "$($v.value)" }
                $settings["$($s.displayName)"] = $vals
            }
            $policies.GroupSettings = $settings
        }

        # ---- branding ----
        Write-Host "Get company branding..."
        $brandErrors = [System.Collections.Generic.List[object]]::new()
        $brand = if ($org) { Invoke-AutodocGraphGet -Uri "$v1/organization/$($org.id)/branding" -Errors $brandErrors -Name 'branding' } else { $null }
        $policies.Branding = [ordered]@{
            Configured        = [bool]($brand -and ($brand.signInPageText -or $brand.bannerLogoRelativeUrl -or $brand.backgroundColor -or $brand.squareLogoRelativeUrl -or $brand.backgroundImageRelativeUrl -or $brand.customAccountResetCredentialsUrl))
            HideKeepMeSignedIn = $(if ($brand) { [bool]$brand.loginPageTextVisibilitySettings.hideKeepMeSignedIn } else { $false })
            ReadError         = $(if ($brandErrors.Count) { $brandErrors[0].Code } else { '' })
        }

        # ---- domains: password expiry ----
        Write-Host "Get domains..."
        $doms = & $get "$v1/domains?`$select=id,isVerified,isDefault,authenticationType,passwordValidityPeriodInDays,passwordNotificationWindowInDays" -All -name 'domains'
        if ($null -ne $doms) {
            $policies.Domains = @($doms | Where-Object { $_.isVerified } | ForEach-Object {
                [ordered]@{
                    Domain                  = $_.id
                    AuthenticationType      = $_.authenticationType
                    PasswordValidityDays    = $_.passwordValidityPeriodInDays
                    PasswordNeverExpires    = ([int64]"0$($_.passwordValidityPeriodInDays)" -ge 2147483647 -or -not $_.passwordValidityPeriodInDays)
                }
            })
        }

        # ---- partners: GDAP and DAP ----
        Write-Host "Get partner relationships..."
        $gdap = & $get "$v1/tenantRelationships/delegatedAdminRelationships" -All -name 'delegatedAdminRelationships'
        $dap  = & $get "$v1/contracts" -All -name 'contracts'
        $policies.Partners = [ordered]@{
            Gdap = @(@($gdap) | Where-Object { $_ } | ForEach-Object {
                [ordered]@{
                    DisplayName = $_.displayName
                    Partner     = "$($_.partner.displayName)"
                    Status      = $_.status
                    EndDateTime = $_.endDateTime
                    AutoExtend  = $_.autoExtendDuration
                    RoleIds     = @($_.accessDetails.unifiedRoles | ForEach-Object { "$($_.roleDefinitionId)" })
                }
            })
            Dap = @(@($dap) | Where-Object { $_ } | ForEach-Object { [ordered]@{ DisplayName = $_.displayName; ContractType = $_.contractType; DefaultDomain = $_.defaultDomainName } })
            GdapReadable = ($null -ne $gdap)
        }

        # ---- cross-tenant access defaults ----
        Write-Host "Get cross-tenant access defaults..."
        $ct = & $get "$v1/policies/crossTenantAccessPolicy/default" -name 'crossTenantAccessPolicy'
        if ($ct) {
            $policies.CrossTenantAccess = [ordered]@{
                B2BInboundUsers   = "$($ct.b2bCollaborationInbound.usersAndGroups.accessType)"
                B2BOutboundUsers  = "$($ct.b2bCollaborationOutbound.usersAndGroups.accessType)"
                InboundTrustMfa   = [bool]$ct.inboundTrust.isMfaAccepted
                InboundTrustDevice = [bool]$ct.inboundTrust.isCompliantDeviceAccepted
            }
        }

        # ---- conditional access: flows, targets, exclusions ----
        Write-Host "Get conditional access policy details..."
        $caPol = & $get "$v1/identity/conditionalAccess/policies" -All -name 'conditionalAccessPolicies'
        if ($null -ne $caPol) {
            $policies.ConditionalAccessFlows = @(@($caPol) | ForEach-Object {
                $c = $_.conditions
                [ordered]@{
                    Id                  = $_.id
                    DisplayName         = $_.displayName
                    State               = $_.state
                    IncludeUsers        = @($c.users.includeUsers)
                    ExcludeUsers        = @($c.users.excludeUsers)
                    ExcludeGroups       = @($c.users.excludeGroups)
                    IncludeRoles        = @($c.users.includeRoles)
                    IncludeApplications = @($c.applications.includeApplications)
                    IncludeUserActions  = @($c.applications.includeUserActions)
                    ClientAppTypes      = @($c.clientAppTypes)
                    TransferMethods     = "$($c.authenticationFlows.transferMethods)"
                    BuiltInControls     = @($_.grantControls.builtInControls)
                    AuthStrengthId      = "$($_.grantControls.authenticationStrength.id)"
                    SignInFrequency     = $(if ($_.sessionControls.signInFrequency.isEnabled) { "$($_.sessionControls.signInFrequency.value) $($_.sessionControls.signInFrequency.type)" } else { '' })
                    PersistentBrowser   = $(if ($_.sessionControls.persistentBrowser.isEnabled) { "$($_.sessionControls.persistentBrowser.mode)" } else { '' })
                }
            })
        }

        # ---- consent grants by users to apps from other tenants ----
        Write-Host "Get delegated consent grants..."
        $grants = & $get "$v1/oauth2PermissionGrants" -All -name 'oauth2PermissionGrants'
        if ($null -ne $grants) {
            $userGrants = @(@($grants) | Where-Object { $_.consentType -eq 'Principal' })
            $byClient = $userGrants | Group-Object clientId
            $tenantId = if ($org) { "$($org.id)" } else { '' }
            $list = foreach ($g in $byClient) {
                $sp = & $get "$v1/servicePrincipals/$($g.Name)?`$select=id,appId,displayName,appOwnerOrganizationId,verifiedPublisher,publisherName" -name "servicePrincipal $($g.Name)"
                if (-not $sp) { continue }
                [ordered]@{
                    AppName           = $sp.displayName
                    AppId             = $sp.appId
                    Publisher         = "$($sp.publisherName)"
                    VerifiedPublisher = "$($sp.verifiedPublisher.displayName)"
                    OtherTenant       = ("$($sp.appOwnerOrganizationId)" -and "$($sp.appOwnerOrganizationId)" -ne $tenantId)
                    Users             = $g.Count
                    Scopes            = ((@($g.Group | ForEach-Object { "$($_.scope)".Trim() -split '\s+' }) | Where-Object { $_ } | Select-Object -Unique) -join ' ')
                }
            }
            $policies.ConsentGrants = @($list)
        }

        # Graph dates can arrive as DateTime (PowerShell 7) or text; always write yyyy-MM-dd HH:mm.
        $isoTime = { param($v) $t = ConvertTo-SafeDateTime -Value $v; if ($t) { $t.ToString('yyyy-MM-dd HH:mm') } else { "$v" } }

        # ---- authentication strengths (built-in and custom) ----
        Write-Host "Get authentication strengths..."
        $strengths = & $get "$v1/policies/authenticationStrengthPolicies" -All -name 'authenticationStrengthPolicies'
        if ($null -ne $strengths) {
            $policies.AuthenticationStrengths = @(@($strengths) | Where-Object { $_ } | ForEach-Object {
                [ordered]@{ Id = "$($_.id)"; DisplayName = "$($_.displayName)"; PolicyType = "$($_.policyType)"; AllowedCombinations = @($_.allowedCombinations | ForEach-Object { "$_" }) } })
        }

        # ---- PIM: activation settings per directory role ----
        Write-Host "Get PIM role settings..."
        $pimUri = "$v1/policies/roleManagementPolicyAssignments?`$filter=scopeId eq '/' and scopeType eq 'DirectoryRole'&`$expand=policy(`$expand=rules)"
        $pim = & $get $pimUri -All -name 'roleManagementPolicyAssignments'
        if ($null -ne $pim) {
            $rule = { param($p, $id) @($p.policy.rules | Where-Object { "$($_.id)" -eq $id })[0] }
            $policies.PimRoleSettings = @(@($pim) | Where-Object { $_ } | ForEach-Object {
                $enable = & $rule $_ 'Enablement_EndUser_Assignment'
                $ctx    = & $rule $_ 'AuthenticationContext_EndUser_Assignment'
                $appr   = & $rule $_ 'Approval_EndUser_Assignment'
                $exp    = & $rule $_ 'Expiration_EndUser_Assignment'
                $permA  = & $rule $_ 'Expiration_Admin_Assignment'
                $permE  = & $rule $_ 'Expiration_Admin_Eligibility'
                [ordered]@{
                    RoleDefinitionId        = "$($_.roleDefinitionId)"
                    MfaOnActivation         = (@($enable.enabledRules) -contains 'MultiFactorAuthentication')
                    AuthContextOnActivation = [bool]$ctx.isEnabled
                    JustificationRequired   = (@($enable.enabledRules) -contains 'Justification')
                    ApprovalRequired        = [bool]$appr.setting.isApprovalRequired
                    MaxActivationDuration   = "$($exp.maximumDuration)"
                    PermanentActiveAllowed  = ($permA -and -not [bool]$permA.isExpirationRequired)
                    PermanentEligibleAllowed = ($permE -and -not [bool]$permE.isExpirationRequired)
                }
            })
        }

        # ---- access reviews ----
        Write-Host "Get access reviews..."
        $ar = & $get "$v1/identityGovernance/accessReviews/definitions?`$select=id,displayName,status,scope,instanceEnumerationScope" -All -name 'accessReviews'
        if ($null -ne $ar) {
            $policies.AccessReviews = @(@($ar) | Where-Object { $_ } | ForEach-Object {
                $scopeText = (@($_.scope, $_.instanceEnumerationScope) | Where-Object { $_ } | ConvertTo-Json -Depth 6 -Compress)
                [ordered]@{
                    DisplayName = "$($_.displayName)"
                    Status      = "$($_.status)"
                    Guests      = ("$scopeText" -match "userType eq 'Guest'")
                    Roles       = ("$scopeText" -match 'roleManagement|roleDefinition|roleAssignmentScheduleInstances|roleEligibilitySchedule')
                }
            })
        }

        # ---- Intune: compliance policies and managed devices ----
        Write-Host "Get Intune compliance and devices..."
        $comp = & $get "$v1/deviceManagement/deviceCompliancePolicies?`$select=id,displayName" -All -name 'deviceCompliancePolicies'
        $mdev = & $get "$v1/deviceManagement/managedDevices?`$select=id,deviceName,userPrincipalName,operatingSystem,complianceState,isEncrypted,lastSyncDateTime" -All -name 'managedDevices'
        if ($null -ne $comp -or $null -ne $mdev) {
            $staleCut = (Get-Date).AddDays(-90)
            $devList = @(@($mdev) | Where-Object { $_ })
            $dev = { param($x) [ordered]@{ Name = "$($x.deviceName)"; User = "$($x.userPrincipalName)"; OS = "$($x.operatingSystem)"; LastSync = (& $isoTime $x.lastSyncDateTime) } }
            $policies.Intune = [ordered]@{
                CompliancePoliciesReadable = ($null -ne $comp)
                CompliancePolicies   = @(@($comp) | Where-Object { $_ } | ForEach-Object { "$($_.displayName)" })
                DevicesReadable      = ($null -ne $mdev)
                ManagedDevices       = $devList.Count
                NonCompliant         = @($devList | Where-Object { "$($_.complianceState)" -eq 'noncompliant' } | ForEach-Object { & $dev $_ })
                NotEncrypted         = @($devList | Where-Object { "$($_.operatingSystem)" -match '^(Windows|macOS)' -and -not [bool]$_.isEncrypted } | ForEach-Object { & $dev $_ })
                Stale90Days          = @($devList | Where-Object { ($t = ConvertTo-SafeDateTime -Value $_.lastSyncDateTime) -and $t -lt $staleCut } | ForEach-Object { & $dev $_ })
            }
        }

        # ---- Identity Protection: open risky users (only when the sign-in already has IdentityRiskyUser.Read.All) ----
        $ctxScopes = @(if (Get-Command Get-MgContext -ErrorAction SilentlyContinue) { (Get-MgContext).Scopes })
        if ($ctxScopes -contains 'IdentityRiskyUser.Read.All') {
            Write-Host "Get risky users..."
            $risky = & $get "$v1/identityProtection/riskyUsers?`$select=id,userPrincipalName,userDisplayName,riskLevel,riskState,riskLastUpdatedDateTime" -All -name 'riskyUsers'
            if ($null -ne $risky) {
                $policies.RiskyUsers = [ordered]@{
                    Readable = $true
                    Open = @(@($risky) | Where-Object { "$($_.riskState)" -in 'atRisk', 'confirmedCompromised' } | ForEach-Object {
                        [ordered]@{ UserPrincipalName = "$($_.userPrincipalName)"; RiskLevel = "$($_.riskLevel)"; RiskState = "$($_.riskState)"; Updated = (& $isoTime $_.riskLastUpdatedDateTime) } })
                }
            }
        }
        else { $policies.RiskyUsers = [ordered]@{ Readable = $false; Open = @() } }

        $policies.ReadErrors = @($errors)
        $policies.CollectedAt = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')

        # ---- per-user: sign-in activity ----
        Write-Host "Get user sign-in activity..."
        $sel = 'id,userPrincipalName,displayName,userType,accountEnabled,createdDateTime,passwordPolicies,onPremisesSyncEnabled'
        $users = & $get "$v1/users?`$select=$sel,signInActivity&`$top=999" -All -name 'users (signInActivity)'
        if ($null -eq $users) {
            Write-Host "  Sign-in activity needs Entra ID P1 and AuditLog.Read.All - reading users without it." -ForegroundColor DarkYellow
            $users = & $get "$v1/users?`$select=$sel&`$top=999" -All -name 'users'
        }
        $fmt = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm:ss') } else { '' } }
        $signIn = @(@($users) | Where-Object { $_ } | ForEach-Object {
            [pscustomobject][ordered]@{
                Id                        = $_.id
                UserPrincipalName         = $_.userPrincipalName
                DisplayName               = $_.displayName
                UserType                  = $_.userType
                AccountEnabled            = [bool]$_.accountEnabled
                CreatedDateTime           = (& $fmt $_.createdDateTime)
                PasswordNeverExpires      = ("$($_.passwordPolicies)" -match 'DisablePasswordExpiration')
                OnPremisesSyncEnabled     = [bool]$_.onPremisesSyncEnabled
                LastSignIn                = (& $fmt $_.signInActivity.lastSignInDateTime)
                LastNonInteractiveSignIn  = (& $fmt $_.signInActivity.lastNonInteractiveSignInDateTime)
                LastSuccessfulSignIn      = (& $fmt $_.signInActivity.lastSuccessfulSignInDateTime)
                SignInActivityAvailable   = ($null -ne $_.PSObject.Properties['signInActivity'])
            }
        })

        # ---- per-user: authentication method registration ----
        Write-Host "Get user registration details..."
        $reg = & $get "$v1/reports/authenticationMethods/userRegistrationDetails?`$top=999" -All -name 'userRegistrationDetails'
        $regRows = @(@($reg) | Where-Object { $_ } | ForEach-Object {
            [pscustomobject][ordered]@{
                Id                     = $_.id
                UserPrincipalName      = $_.userPrincipalName
                UserType               = $_.userType
                IsAdmin                = [bool]$_.isAdmin
                IsMfaRegistered        = [bool]$_.isMfaRegistered
                IsMfaCapable           = [bool]$_.isMfaCapable
                IsSsprRegistered       = [bool]$_.isSsprRegistered
                IsPasswordlessCapable  = [bool]$_.isPasswordlessCapable
                MethodsRegistered      = (@($_.methodsRegistered) -join ';')
                DefaultMfaMethod       = "$($_.defaultMfaMethod)"
                SystemPreferredMethods = (@($_.systemPreferredAuthenticationMethods) -join ';')
            }
        })

        # ---- export ----
        Write-Host "Export tenant policies to files..."
        $flat = @(ConvertTo-AutodocSettingRows -InputObject $policies)
        Export-InventoryData -Data $flat -JsonData $policies -BaseName 'TenantPolicies' -Paths $Paths -JsonDepth 8
        if ($signIn.Count) { Export-InventoryData -Data $signIn -BaseName 'UserSignInActivity' -Paths $Paths }
        if ($regRows.Count) { Export-InventoryData -Data $regRows -BaseName 'UserRegistrationDetails' -Paths $Paths }

        Write-Host ("Done. {0} settings, {1} users with sign-in data, {2} with registration data, {3} settings could not be read." -f $flat.Count, $signIn.Count, $regRows.Count, $errors.Count) -ForegroundColor DarkGreen
        Write-Host "End $Section" -ForegroundColor Green
        return @{ TenantPolicies = $policies; UserSignInActivity = $signIn; UserRegistrationDetails = $regRows }
    }
    catch {
        Write-Host "ERROR on $Section" -ForegroundColor Red
        Write-Host "ERROR:" (Get-AutodocErrorDetail $_)
    }
}

function ConvertTo-AutodocSettingRows {
    <#
        Flattens a nested settings object into rows (Setting = dotted path,
        Value = text) for the CSV and Excel copies of TenantPolicies.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][AllowNull()][AllowEmptyCollection()]$InputObject, [string]$Prefix = '')

    if ($null -eq $InputObject) { [pscustomobject]@{ Setting = $Prefix; Value = '' }; return }

    if ($InputObject -is [System.Collections.IDictionary]) {
        foreach ($k in $InputObject.Keys) {
            $path = if ($Prefix) { "$Prefix.$k" } else { "$k" }
            ConvertTo-AutodocSettingRows -InputObject $InputObject[$k] -Prefix $path
        }
        return
    }
    if ($InputObject -is [System.Array]) {
        $simple = @($InputObject | Where-Object { $_ -is [System.Collections.IDictionary] -or $_ -is [System.Management.Automation.PSCustomObject] }).Count -eq 0
        if ($simple) { [pscustomobject]@{ Setting = $Prefix; Value = (@($InputObject) -join '; ') }; return }
        $i = 0
        foreach ($item in $InputObject) { ConvertTo-AutodocSettingRows -InputObject $item -Prefix "$Prefix[$i]"; $i++ }
        return
    }
    if ($InputObject -is [System.Management.Automation.PSCustomObject]) {
        foreach ($p in $InputObject.PSObject.Properties) { ConvertTo-AutodocSettingRows -InputObject $p.Value -Prefix "$Prefix.$($p.Name)" }
        return
    }
    [pscustomobject]@{ Setting = $Prefix; Value = "$InputObject" }
}
