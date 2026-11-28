# Autodoc v1.0
function Get-RecommendationData {
    <#
        Builds everything the "Entra ID recommendations" report shows (Word,
        Excel and map), so the three files always agree.

        - Improvements: rules from Entra\Config\Recommendations.json checked
          against the export. A rule is reported only when it triggers. Each row:
          Id, Area, AreaName, Severity, Title, Finding, Recommendation, Count,
          Reference, plus Objects (the affected objects, for the Excel detail).

        Everything is read from the export's JSON files; nothing is fetched from
        Graph here. Build-EntraRecommendationReport saves this result as JSON and the
        Word, Excel and map files are built from that JSON file.

        Language: 'sv' or 'en' (texts come from the JSON, English as fallback).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [string]$Language = 'sv',
        [int]$InactiveDays = 90,
        [int]$GlobalAdminMax = 5
    )

    $lang = if ("$Language" -eq 'en') { 'en' } else { 'sv' }
    $entraRoot = Split-Path (Split-Path (Split-Path $PSScriptRoot))   # Functions\Reports\Recommendations -> Entra
    $cfg = Read-AutodocJson -Path (Join-Path $entraRoot 'Config\Recommendations.json') -AsHashtable

    function Pick($entry) { if ($entry -and "$($entry[$lang])") { "$($entry[$lang])" } elseif ($entry) { "$($entry['en'])" } else { '' } }
    function Share([double]$part, [double]$whole) {
        if ($whole -le 0) { return '0 %' }
        $s = '{0:0.#}' -f (100 * $part / $whole)
        if ($lang -eq 'sv') { $s = $s -replace '\.', ',' }
        "$s %"
    }
    function IsYes($v) { $v -eq $true -or "$v" -match '^(Yes|True)$' }

    $privRoles = @(
        'Global Administrator','Privileged Role Administrator','Privileged Authentication Administrator',
        'Security Administrator','Conditional Access Administrator','Application Administrator',
        'Cloud Application Administrator','User Administrator','Exchange Administrator',
        'SharePoint Administrator','Intune Administrator','Hybrid Identity Administrator',
        'Domain Name Administrator','Authentication Administrator','Authentication Policy Administrator'
    )

    # ---- export data ----
    $tenant   = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'TenantInformation') | Select-Object -First 1
    $users    = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'UserInformation')
    $groups   = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'EntraGroups')
    $apps     = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'AppRegEnterpriseApps')
    $eapps    = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'EnterpriseApps')
    $rbac     = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'RBAC')
    $skus     = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'LicensesInformation')
    $sspr     = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'PasswordReset') | Select-Object -First 1
    $caRoot   = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'ConditionalAccess') | Select-Object -First 1
    $policies = @()
    if ($caRoot) {
        $policies = if ($caRoot.PSObject.Properties.Name -contains 'ConditionalAccessPolicies') { @($caRoot.ConditionalAccessPolicies) }
                    else { @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'ConditionalAccess' | Where-Object { $_.RecordType -eq 'Policy' }) }
    }

    $rows = [System.Collections.Generic.List[object]]::new()
    function Add-Rule {
        param([string]$Id, [int]$Count, $Extra = '', $Objects = @(), [string]$Severity)
        $r = $cfg.Rules[$Id]
        if (-not $r) { return }
        $sev = if ($Severity) { $Severity } else { "$($r.Severity)" }
        $rows.Add([pscustomobject]@{
            Id             = $Id
            Area           = "$($r.Area)"
            AreaName       = (Pick $cfg.Areas["$($r.Area)"])
            Severity       = $sev
            Title          = (Pick $r.Title)
            Finding        = ((Pick $r.Finding) -f $Count, $Extra)
            Recommendation = (Pick $r.Recommendation)
            Count          = $Count
            Extra          = "$Extra"
            Reference      = "$($r.Reference)"
            Objects        = @($Objects)
        })
    }

    # ---- users ----
    if ($users.Count) {
        $enabledMembers = @($users | Where-Object { (IsYes $_.AccountEnabled) -and "$($_.UserType)" -ne 'Guest' })
        $pwdOnly = @($enabledMembers | Where-Object {
            $m = @("$($_.AuthenticationMethods)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'Password' })
            $m.Count -eq 0
        })
        if ($pwdOnly.Count) {
            $sev = if ($pwdOnly.Count / [math]::Max(1, $enabledMembers.Count) -ge 0.05) { 'HIGH' } else { 'MEDIUM' }
            Add-Rule 'MFA_PASSWORD_ONLY' $pwdOnly.Count (Share $pwdOnly.Count $enabledMembers.Count) `
                @($pwdOnly | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = $_.UserPrincipalName } }) -Severity $sev
        }
        $disLic = @($users | Where-Object { -not (IsYes $_.AccountEnabled) -and [int]"0$($_.AssignedLicenseCount)" -gt 0 })
        if ($disLic.Count) {
            Add-Rule 'USERS_DISABLED_LICENSED' $disLic.Count '' @($disLic | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = "$($_.UserPrincipalName) | $($_.AssignedLicenses)" } })
        }
        $guests = @($users | Where-Object { "$($_.UserType)" -eq 'Guest' })
        if ($guests.Count) {
            Add-Rule 'GUESTS_REVIEW' $guests.Count (Share $guests.Count $users.Count) @($guests | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = $_.UserPrincipalName } })
        }
    }

    # ---- privileged access ----
    $active   = @($rbac | Where-Object { $_.RecordType -eq 'RoleAssignmentActive' })
    $eligible = @($rbac | Where-Object { $_.RecordType -eq 'RoleAssignmentEligible' })
    if ($active.Count -or $eligible.Count) {
        $ga = @($active | Where-Object { "$($_.RoleDefinitionName)" -eq 'Global Administrator' })
        $gaObjects = @($ga | ForEach-Object { [pscustomobject]@{ Name = $_.PrincipalDisplayName; Detail = "$($_.PrincipalType)" } })
        if ($ga.Count -ge $GlobalAdminMax) { Add-Rule 'GA_TOO_MANY' $ga.Count $GlobalAdminMax $gaObjects }
        elseif ($ga.Count -lt 2)          { Add-Rule 'GA_TOO_FEW'  $ga.Count '' $gaObjects }

        $privActive = @($active | Where-Object { $privRoles -contains "$($_.RoleDefinitionName)" -and "$($_.PrincipalType)" -ne 'ServicePrincipal' })
        $privElig   = @($eligible | Where-Object { $privRoles -contains "$($_.RoleDefinitionName)" })
        if ($privActive.Count -gt $privElig.Count) {
            Add-Rule 'PIM_NOT_USED' $privActive.Count $privElig.Count @($privActive | ForEach-Object { [pscustomobject]@{ Name = $_.PrincipalDisplayName; Detail = $_.RoleDefinitionName } })
        }
        $spPriv = @($active | Where-Object { $privRoles -contains "$($_.RoleDefinitionName)" -and "$($_.PrincipalType)" -eq 'ServicePrincipal' })
        if ($spPriv.Count) {
            Add-Rule 'PRIV_SERVICE_PRINCIPAL' $spPriv.Count '' @($spPriv | ForEach-Object { [pscustomobject]@{ Name = $_.PrincipalDisplayName; Detail = $_.RoleDefinitionName } })
        }
    }

    # ---- conditional access ----
    if ($policies.Count) {
        $enabled = @($policies | Where-Object { "$($_.State)" -eq 'enabled' })
        $polObj  = { param($list) @($list | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = "$($_.State)" } }) }
        $mfaAll = @($enabled | Where-Object {
            "$($_.IncludeUsersRaw)" -match '(^|;)All($|;)' -and ("$($_.BuiltInControls)" -match 'mfa' -or "$($_.AuthenticationStrengthId)")
        })
        if (-not $mfaAll.Count) { Add-Rule 'CA_NO_MFA_ALL' 0 }
        $legacy = @($enabled | Where-Object { "$($_.BuiltInControls)" -match 'block' -and "$($_.ClientAppTypes)" -match 'exchangeActiveSync|other' })
        if (-not $legacy.Count) { Add-Rule 'CA_LEGACY_AUTH' 0 }
        $risk = @($enabled | Where-Object { "$($_.SignInRiskLevels)" -or "$($_.UserRiskLevels)" })
        if (-not $risk.Count) { Add-Rule 'CA_RISK_POLICIES' 0 }
        $ro = @($policies | Where-Object { "$($_.State)" -match 'report' })
        if ($ro.Count) { Add-Rule 'CA_REPORT_ONLY' $ro.Count '' (& $polObj $ro) }
        $off = @($policies | Where-Object { "$($_.State)" -eq 'disabled' })
        if ($off.Count) { Add-Rule 'CA_DISABLED' $off.Count '' (& $polObj $off) }
        $excl = @($enabled | Where-Object { $_.ExcludeUsersResolved -or $_.ExcludeGroupsResolved -or $_.ExcludeRolesResolved -or $_.ExcludeApplicationsResolved -or $_.ExcludeLocationsResolved })
        if ($excl.Count) { Add-Rule 'CA_EXCLUSIONS' $excl.Count '' (& $polObj $excl) }
    }

    # ---- app registrations ----
    if ($apps.Count) {
        $appObj = { param($list, $what) @($list | ForEach-Object { [pscustomobject]@{ Name = $_.AppName; Detail = (& $what $_) } }) }
        $high = @($apps | Where-Object { (Get-AppRiskFinding -App $_).Risk -eq 'High' })
        if ($high.Count) { Add-Rule 'APP_HIGH_RISK' $high.Count '' (& $appObj $high { param($a) (Get-AppRiskFinding -App $a).Reason }) }
        $noOwner = @($apps | Where-Object { "$($_.OwnerInfo)" -eq 'MissingOwners' -or -not $_.OwnerInfo })
        if ($noOwner.Count) { Add-Rule 'APP_NO_OWNER' $noOwner.Count '' (& $appObj $noOwner { param($a) "$($a.AppId)" }) }
        $expired = @($apps | Where-Object { "$($_.CredentialExpired)" -eq 'Yes' })
        if ($expired.Count) { Add-Rule 'APP_CRED_EXPIRED' $expired.Count '' (& $appObj $expired { param($a) "$($a.NearestCredentialExpiry)" }) }
        $soon = @($apps | Where-Object { "$($_.CredentialExpiresWithin30Days)" -eq 'Yes' })
        if ($soon.Count) { Add-Rule 'APP_CRED_EXPIRING' $soon.Count '' (& $appObj $soon { param($a) "$($a.NearestCredentialExpiry)" }) }
        $secrets = @($apps | Where-Object { "$($_.HasSecrets)" -eq 'Yes' })
        if ($secrets.Count) { Add-Rule 'APP_SECRETS' $secrets.Count '' (& $appObj $secrets { param($a) "$($a.SecretCount) secret(s)" }) }
    }

    # ---- enterprise apps ----
    if ($eapps.Count) {
        $own = @($eapps | Where-Object { "$($_.AppOrigin)" -eq 'This tenant' })
        $cut = (Get-Date).AddDays(-$InactiveDays)
        $inactive = @(foreach ($e in $own) {
            if ("$($e.HasSecrets)" -ne 'Yes' -and "$($e.HasCertificates)" -ne 'Yes') { continue }
            if ("$($e.CredentialExpired)" -eq 'Yes') { continue }
            $last = ConvertTo-SafeDateTime -Value $e.LastSignInDateTime
            if (-not $last -or $last -lt $cut) { $e }
        })
        if ($inactive.Count) {
            Add-Rule 'EAPP_INACTIVE' $inactive.Count $InactiveDays @($inactive | ForEach-Object { [pscustomobject]@{ Name = $_.AppName; Detail = "$($_.LastSignInDateTime)" } })
        }
        $open = @($own | Where-Object { (IsYes $_.SSOConfigured) -and -not (IsYes $_.AppRoleAssignmentRequired) })
        if ($open.Count) { Add-Rule 'EAPP_ASSIGNMENT_NOT_REQUIRED' $open.Count '' @($open | ForEach-Object { [pscustomobject]@{ Name = $_.AppName; Detail = "$($_.SSOType)" } }) }
    }

    # ---- password reset ----
    if ($sspr) {
        $scope = "$($sspr.SsprEnabledScope)"
        $isAll = $scope -eq 'All' -or ($scope -eq 'Selected' -and "$($sspr.SsprSelectedGroupId)" -eq 'all_users')
        if (-not $isAll) { Add-Rule 'SSPR_NOT_ALL' 0 $(if ($scope) { $scope } else { 'None' }) }
        $methods = @("$($sspr.MethodsAvailableToUsers)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
        if ($methods.Count -lt 2) { Add-Rule 'SSPR_FEW_METHODS' $methods.Count ($methods -join ', ') }
        if (IsYes $sspr.SecurityQuestionsEnabled) { Add-Rule 'SSPR_SECURITY_QUESTIONS' 1 }
    }

    # ---- groups ----
    if ($groups.Count) {
        $cloudNoOwner = @($groups | Where-Object { "$($_.Source)" -eq 'Cloud' -and -not "$($_.Owners)".Trim() })
        if ($cloudNoOwner.Count) { Add-Rule 'GROUPS_NO_OWNER' $cloudNoOwner.Count '' @($cloudNoOwner | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = "$($_.GroupCategory)" } }) }
        $empty = @($groups | Where-Object { "$($_.MemberCount)" -match '^\d+$' -and [int]$_.MemberCount -eq 0 -and -not $_.DynamicGroupMembershipRule })
        if ($empty.Count) { Add-Rule 'GROUPS_EMPTY' $empty.Count '' @($empty | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = "$($_.Source)" } }) }
    }

    # ---- licences ----
    if ($skus.Count) {
        $purchased = @($skus | Where-Object { (Get-LicenseSkuCategory -SkuPartNumber $_.skuPartNumber -EnabledUnits ([int]$_.enabledUnits)) -eq 'Purchased' })
        $free = [int](($purchased | Measure-Object enabledUnits -Sum).Sum) - [int](($purchased | Measure-Object consumedUnits -Sum).Sum)
        if ($free -gt 0) {
            Add-Rule 'LICENSE_UNUSED' $free '' @($purchased | Where-Object { [int]$_.enabledUnits -gt [int]$_.consumedUnits } |
                ForEach-Object { [pscustomobject]@{ Name = $_.skuPartNumber; Detail = "$([int]$_.enabledUnits - [int]$_.consumedUnits) of $($_.enabledUnits) unused" } })
        }
    }

    # ==== tenant policies and settings (dataset TenantPolicies) ====
    # Rules below only run for the parts of TenantPolicies that could be read;
    # an export made before this dataset existed simply skips them.
    $tp      = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'TenantPolicies') | Select-Object -First 1
    $signIns = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'UserSignInActivity')
    $regs    = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'UserRegistrationDetails')
    $has     = { param($o, $name) $o -and ($o.PSObject.Properties.Name -contains $name) -and $null -ne $o.$name }
    $objUser = { param($list, $detail) @($list | ForEach-Object { [pscustomobject]@{ Name = $_.UserPrincipalName; Detail = (& $detail $_) } }) }
    $privRoleIds = @(
        '62e90394-69f5-4237-9190-012177145e10','e8611ab8-c189-46e8-94e1-60213ab1f814','7be44c8a-adaf-4e2a-84d6-ab2649e08a13',
        '194ae4cb-b126-40b2-bd5b-6091b380977d','b1be1c3e-b65d-4f19-8427-f6fa0d97feb9','9b895d92-2cd3-44c7-9d02-a6ac2d5ea5c3',
        '158c047a-c907-4556-b7ef-446551a6b5f7','fe930be7-5e62-47db-91af-98c3a49a38b1','29232cdf-9323-42fd-ade2-1d097af3e4de',
        'f28a1f50-f6e7-4571-818b-6a12f2af6b6c','3a2c62db-5318-420d-8d74-23affee5d9d5','8ac3fc64-6eca-42ea-9e69-59f4c7b60eb2',
        '8329153b-31d0-4727-b945-745eb3bc5f31','c4e39bd9-1100-46d3-8c65-fb160da0071f','0526716b-113d-4c15-b2c8-68e3c22b9f80'
    )
    $now = Get-Date
    $cut = $now.AddDays(-$InactiveDays)
    $lastOf = { param($u)
        $d = @($u.LastSignIn, $u.LastNonInteractiveSignIn, $u.LastSuccessfulSignIn) | ForEach-Object { ConvertTo-SafeDateTime -Value $_ } | Where-Object { $_ } | Sort-Object -Descending | Select-Object -First 1
        $d
    }

    # ---- users: inactive members and guests (needs sign-in activity) ----
    $withActivity = @($signIns | Where-Object { IsYes $_.SignInActivityAvailable })
    if ($withActivity.Count) {
        $old = @($withActivity | Where-Object { (IsYes $_.AccountEnabled) -and ($c = ConvertTo-SafeDateTime -Value $_.CreatedDateTime) -and $c -lt $cut })
        $staleM = @($old | Where-Object { "$($_.UserType)" -ne 'Guest' -and $($l = & $lastOf $_; -not $l -or $l -lt $cut) })
        $staleG = @($old | Where-Object { "$($_.UserType)" -eq 'Guest' -and $($l = & $lastOf $_; -not $l -or $l -lt $cut) })
        $lastText = { param($u) $l = & $lastOf $u; if ($l) { $l.ToString('yyyy-MM-dd') } else { 'never' } }
        if ($staleM.Count) { Add-Rule 'USERS_STALE'  $staleM.Count $InactiveDays (& $objUser $staleM $lastText) }
        if ($staleG.Count) { Add-Rule 'GUESTS_STALE' $staleG.Count $InactiveDays (& $objUser $staleG $lastText) }
    }

    # ---- privileged access: MFA, synced, licensed, emergency access, crowded roles ----
    $userById = @{}
    foreach ($u in $users)   { if ($u.Id) { $userById["$($u.Id)"] = $u } }
    $signInById = @{}
    foreach ($u in $signIns) { if ($u.Id) { $signInById["$($u.Id)"] = $u } }
    $privAssign = @($rbac | Where-Object { $_.RecordType -in 'RoleAssignmentActive', 'RoleAssignmentEligible' -and "$($_.PrincipalType)" -eq 'User' -and ($privRoles -contains "$($_.RoleDefinitionName)" -or $privRoleIds -contains "$($_.RoleDefinitionId)") })

    if ($regs.Count) {
        $adminsNoMfa = @($regs | Where-Object { (IsYes $_.IsAdmin) -and -not (IsYes $_.IsMfaRegistered) })
        if ($adminsNoMfa.Count) { Add-Rule 'ADMINS_NOT_MFA_REGISTERED' $adminsNoMfa.Count '' (& $objUser $adminsNoMfa { param($u) "default: $($u.DefaultMfaMethod)" }) }
    }
    if ($privAssign.Count) {
        $synced = @($privAssign | Where-Object {
            $u = $userById["$($_.PrincipalId)"]; $s = $signInById["$($_.PrincipalId)"]
            ($u -and (IsYes $u.OnPremisesSyncEnabled)) -or ($s -and (IsYes $s.OnPremisesSyncEnabled))
        })
        if ($synced.Count) { Add-Rule 'ADMINS_SYNCED' $synced.Count '' @($synced | ForEach-Object { [pscustomobject]@{ Name = $_.PrincipalDisplayName; Detail = $_.RoleDefinitionName } }) }
        $licensed = @($privAssign | Group-Object PrincipalId | ForEach-Object {
            $u = $userById["$($_.Name)"]
            if ($u -and [int]"0$($u.AssignedLicenseCount)" -gt 0) { [pscustomobject]@{ Name = $u.UserPrincipalName; Detail = (@($_.Group.RoleDefinitionName | Select-Object -Unique) -join ', ') } }
        })
        if ($licensed.Count) { Add-Rule 'ADMINS_LICENSED' $licensed.Count '' $licensed }
    }
    $roleLimit = 4
    $crowded = @($active | Where-Object { $privRoles -contains "$($_.RoleDefinitionName)" -and "$($_.RoleDefinitionName)" -ne 'Global Administrator' } |
        Group-Object RoleDefinitionName | Where-Object { $_.Count -gt $roleLimit })
    if ($crowded.Count) { Add-Rule 'PRIV_ROLE_MANY_MEMBERS' $crowded.Count $roleLimit @($crowded | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Detail = "$($_.Count) active" } }) }
    $syncAccounts = @($active | Where-Object { "$($_.RoleDefinitionId)" -eq 'd29b2b05-8046-44ba-8758-1e26182fcf32' -or "$($_.RoleDefinitionName)" -eq 'Directory Synchronization Accounts' })
    if ($syncAccounts.Count -gt 1) { Add-Rule 'SYNC_ACCOUNTS_REVIEW' $syncAccounts.Count '' @($syncAccounts | ForEach-Object { [pscustomobject]@{ Name = $_.PrincipalDisplayName; Detail = $_.PrincipalType } }) }

    # MFA coverage from the registration report is more accurate than the method list
    if ($regs.Count) {
        $old = @($rows | Where-Object Id -eq 'MFA_PASSWORD_ONLY')
        foreach ($o in $old) { [void]$rows.Remove($o) }
        $enabledIds = @{}
        foreach ($u in $users) { if ((IsYes $u.AccountEnabled) -and "$($u.UserType)" -ne 'Guest') { $enabledIds["$($u.Id)"] = $true } }
        $members = @($regs | Where-Object { "$($_.UserType)" -ne 'guest' -and ($enabledIds.Count -eq 0 -or $enabledIds.ContainsKey("$($_.Id)")) })
        $noMfa = @($members | Where-Object { -not (IsYes $_.IsMfaRegistered) })
        if ($noMfa.Count) {
            $sev = if ($noMfa.Count / [math]::Max(1, $members.Count) -ge 0.05) { 'HIGH' } else { 'MEDIUM' }
            Add-Rule 'MFA_PASSWORD_ONLY' $noMfa.Count (Share $noMfa.Count $members.Count) (& $objUser $noMfa { param($u) "methods: $($u.MethodsRegistered)" }) -Severity $sev
        }
    }

    if ($tp) {
        $org  = $tp.Organization
        $auth = $tp.AuthorizationPolicy
        $flows = @($tp.ConditionalAccessFlows | Where-Object { $_ })
        $enabledFlows = @($flows | Where-Object { "$($_.State)" -eq 'enabled' })

        # ---- baseline: security defaults vs conditional access ----
        if (& $has $tp 'SecurityDefaults') {
            $sdOn = IsYes $tp.SecurityDefaults.IsEnabled
            $caOn = if ($flows.Count) { $enabledFlows.Count } else { @($policies | Where-Object { "$($_.State)" -eq 'enabled' }).Count }
            if (-not $sdOn -and $caOn -eq 0) { Add-Rule 'NO_BASELINE_PROTECTION' 0 }
            if ($sdOn -and $org -and ((IsYes $org.EntraIdP1) -or (IsYes $org.EntraIdP2))) { Add-Rule 'SECURITY_DEFAULTS_WITH_P1' 0 }
        }

        # ---- conditional access details (from the flows list) ----
        if ($flows.Count) {
            $hasMfaGrant = { param($p) (@($p.BuiltInControls) -contains 'mfa') -or "$($p.AuthStrengthId)" }
            $targetsAll   = { param($p) @($p.IncludeUsers) -contains 'All' }
            $targetsAdmin = { param($p) @(@($p.IncludeRoles) | Where-Object { $privRoleIds -contains "$_" }).Count -gt 0 }
            $sdOn = (& $has $tp 'SecurityDefaults') -and (IsYes $tp.SecurityDefaults.IsEnabled)
            if (-not $sdOn -and $enabledFlows.Count) {
                $adminMfa = @($enabledFlows | Where-Object { (& $hasMfaGrant $_) -and ((& $targetsAll $_) -or (& $targetsAdmin $_)) })
                if (-not $adminMfa.Count) { Add-Rule 'CA_NO_MFA_ADMINS' 0 }
                # built-in "Phishing-resistant MFA" or a custom strength that only allows phishing-resistant methods
                $phishIds = @('00000000-0000-0000-0000-000000000004') + @(@($tp.AuthenticationStrengths) | Where-Object {
                    $combos = @($_.AllowedCombinations | Where-Object { $_ })
                    $combos.Count -and -not @($combos | Where-Object { "$_" -notmatch '^(fido2|windowsHelloForBusiness|x509CertificateMultiFactor)$' }).Count
                } | ForEach-Object { "$($_.Id)" })
                $phish = @($enabledFlows | Where-Object { $phishIds -contains "$($_.AuthStrengthId)" -and ((& $targetsAdmin $_) -or (& $targetsAll $_)) })
                if (-not $phish.Count) { Add-Rule 'ADMINS_NO_PHISHING_RESISTANT' 0 }
                $dcf = @($enabledFlows | Where-Object { "$($_.TransferMethods)" -match 'deviceCodeFlow' -and @($_.BuiltInControls) -contains 'block' })
                if (-not $dcf.Count) { Add-Rule 'CA_DEVICE_CODE_NOT_BLOCKED' 0 }
                $sif = @($enabledFlows | Where-Object { "$($_.SignInFrequency)" -and ((& $targetsAdmin $_) -or (& $targetsAll $_)) })
                if (-not $sif.Count) { Add-Rule 'CA_ADMIN_SIGNIN_FREQUENCY' 0 }
            }

            # emergency access: a Global Administrator excluded from every enabled policy
            if ($enabledFlows.Count) {
                $members = @{}
                $gm = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'GroupMembers')
                foreach ($m in $gm) { $k = "$($m.GroupId)"; if (-not $members.ContainsKey($k)) { $members[$k] = [System.Collections.Generic.List[string]]::new() }; $members[$k].Add("$($m.UserId)") }
                $excludedFrom = { param($p, $userId)
                    if (@($p.ExcludeUsers) -contains $userId) { return $true }
                    foreach ($g in @($p.ExcludeGroups)) { if ($members.ContainsKey("$g") -and $members["$g"].Contains($userId)) { return $true } }
                    $false
                }
                $gaUsers = @($active | Where-Object { "$($_.RoleDefinitionName)" -eq 'Global Administrator' -and "$($_.PrincipalType)" -eq 'User' } | Select-Object -ExpandProperty PrincipalId -Unique)
                $breakGlass = @(foreach ($id in $gaUsers) { if (@($enabledFlows | Where-Object { -not (& $excludedFrom $_ "$id") }).Count -eq 0) { $id } })
                if ($gaUsers.Count -and -not $breakGlass.Count) { Add-Rule 'EMERGENCY_ACCESS_MISSING' 0 }
            }
        }

        # ---- authentication methods and passwords ----
        if (& $has $tp 'AuthenticationMethods') {
            $am = $tp.AuthenticationMethods
            $state = { param($id) $m = $am.Methods; if ($m -and ($m.PSObject.Properties.Name -contains $id)) { "$($m.$id)" } else { '' } }
            $weak = @('Sms', 'Voice') | Where-Object { (& $state $_) -eq 'enabled' }
            if (@($weak).Count) { Add-Rule 'AUTH_WEAK_METHODS' @($weak).Count (($weak | ForEach-Object { if ($_ -eq 'Voice') { 'voice call' } else { 'SMS' } }) -join ', ') }
            if ((& $state 'MicrosoftAuthenticator') -and (& $state 'MicrosoftAuthenticator') -ne 'enabled') { Add-Rule 'AUTH_AUTHENTICATOR_OFF' 0 }
            if ((& $state 'Fido2') -and (& $state 'Fido2') -ne 'enabled') { Add-Rule 'AUTH_PASSKEY_OFF' 0 }
            if ("$($am.RegistrationCampaign)" -eq 'disabled') { Add-Rule 'AUTH_REGISTRATION_CAMPAIGN_OFF' 0 }
            if ("$($am.SystemPreferredMfa)" -eq 'disabled') { Add-Rule 'AUTH_SYSTEM_PREFERRED_OFF' 0 }
            if ("$($am.PolicyMigrationState)" -and "$($am.PolicyMigrationState)" -ne 'migrationComplete') { Add-Rule 'AUTH_POLICY_NOT_MIGRATED' 0 "$($am.PolicyMigrationState)" }
        }
        if (& $has $tp 'GroupSettings') {
            $gsAll = $tp.GroupSettings
            $pw = if ($gsAll.PSObject.Properties.Name -contains 'Password Rule Settings') { $gsAll.'Password Rule Settings' } else { $null }
            if (-not $pw -or "$($pw.EnableBannedPasswordCheck)" -ne 'True' -or -not "$($pw.BannedPasswordList)".Trim()) { Add-Rule 'PASSWORD_PROTECTION_CUSTOM' 0 }
            if ($org -and (IsYes $org.OnPremisesSyncEnabled)) {
                $mode = if ($pw) { "$($pw.BannedPasswordCheckOnPremisesMode)" } else { '' }
                $onOn = if ($pw) { "$($pw.EnableBannedPasswordCheckOnPremises)" } else { 'True' }
                if ($onOn -ne 'True' -or ($mode -and $mode -ne 'Enforce') -or -not $mode) {
                    Add-Rule 'PASSWORD_PROTECTION_ONPREM' 0 $(if ($onOn -ne 'True') { 'off' } elseif ($mode) { $mode } else { 'Audit (default)' })
                }
            }
            $uni = if ($gsAll.PSObject.Properties.Name -contains 'Group.Unified') { $gsAll.'Group.Unified' } else { $null }
            if (-not $uni -or "$($uni.EnableGroupCreation)" -ne 'False') { Add-Rule 'USERS_CREATE_M365_GROUPS' 0 }
        }
        $domainExpiry = @()
        if (& $has $tp 'Domains') {
            $domainExpiry = @($tp.Domains | Where-Object { $_ -and -not (IsYes $_.PasswordNeverExpires) })
            if ($domainExpiry.Count) {
                Add-Rule 'PASSWORD_EXPIRY_ON' $domainExpiry.Count ((@($domainExpiry | ForEach-Object { "$($_.Domain): $($_.PasswordValidityDays) d" })) -join ', ') `
                    @($domainExpiry | ForEach-Object { [pscustomobject]@{ Name = $_.Domain; Detail = "$($_.PasswordValidityDays) days" } })
                $neverCloud = @($signIns | Where-Object { (IsYes $_.PasswordNeverExpires) -and -not (IsYes $_.OnPremisesSyncEnabled) -and (IsYes $_.AccountEnabled) })
                if ($neverCloud.Count) { Add-Rule 'USERS_PASSWORD_NEVER_EXPIRES' $neverCloud.Count '' (& $objUser $neverCloud { param($u) "$($u.UserType)" }) }
            }
        }
        if (& $has $tp 'Branding') {
            if (-not (IsYes $tp.Branding.Configured) -and "$($tp.Branding.ReadError)" -in '', '404') { Add-Rule 'BRANDING_MISSING' 0 }
            if (-not (IsYes $tp.Branding.HideKeepMeSignedIn)) { Add-Rule 'KMSI_SHOWN' 0 }
        }
        if ((& $has $tp 'ActivityTimeout') -and [int]"0$($tp.ActivityTimeout.Policies)" -eq 0) { Add-Rule 'IDLE_TIMEOUT_OFF' 0 }

        # ---- guests and external collaboration ----
        if ($auth) {
            switch ("$($auth.GuestUserRoleId)") {
                'a0b1b346-4d3e-4e8b-98f8-753987be4970' { Add-Rule 'GUEST_ACCESS_SAME_AS_MEMBERS' 0 }
                '10dae51f-b6af-4016-8d66-8c2a99b929b3' { Add-Rule 'GUEST_ACCESS_LIMITED' 0 }
            }
            switch ("$($auth.AllowInvitesFrom)") {
                'everyone'                          { Add-Rule 'GUEST_INVITE_EVERYONE' 0 }
                'adminsGuestInvitersAndAllMembers' { Add-Rule 'GUEST_INVITE_MEMBERS' 0 }
            }
            if (IsYes $auth.AllowEmailVerifiedUsersToJoinOrganization) { Add-Rule 'SELF_SERVICE_SIGNUP' 0 }

            # ---- consent ----
            $grantPol = @($auth.PermissionGrantPoliciesAssigned | ForEach-Object { "$_" })
            if (@($grantPol | Where-Object { $_ -match '^ManagePermissionGrantsForSelf\.microsoft-user-default-legacy$' }).Count) { Add-Rule 'USER_CONSENT_ALL' 0 }
            if (@($grantPol | Where-Object { $_ -like 'ManagePermissionGrantsForOwnedResource.*' }).Count) { Add-Rule 'GROUP_OWNER_CONSENT' 0 }

            # ---- what users may create ----
            if (IsYes $auth.AllowedToCreateApps)           { Add-Rule 'USERS_CREATE_APPS' 0 }
            if (IsYes $auth.AllowedToCreateTenants)        { Add-Rule 'USERS_CREATE_TENANTS' 0 }
            if (IsYes $auth.AllowedToCreateSecurityGroups) { Add-Rule 'USERS_CREATE_SECURITY_GROUPS' 0 }
        }
        if ((& $has $tp 'AdminConsentRequest') -and -not (IsYes $tp.AdminConsentRequest.IsEnabled)) { Add-Rule 'ADMIN_CONSENT_WORKFLOW_OFF' 0 }
        if (& $has $tp 'ConsentGrants') {
            $unverified = @($tp.ConsentGrants | Where-Object { $_ -and (IsYes $_.OtherTenant) -and -not "$($_.VerifiedPublisher)" })
            if ($unverified.Count) { Add-Rule 'CONSENT_UNVERIFIED_PUBLISHER' $unverified.Count '' @($unverified | ForEach-Object { [pscustomobject]@{ Name = $_.AppName; Detail = "$($_.Users) users: $($_.Scopes)" } }) }
        }

        # ---- devices ----
        if (& $has $tp 'DeviceRegistration') {
            $dr = $tp.DeviceRegistration
            if ("$($dr.AllowedToJoin)" -eq 'All') { Add-Rule 'DEVICE_JOIN_ALL' 0 }
            $caJoinMfa = @($enabledFlows | Where-Object { @($_.IncludeUserActions) -match 'registerdevice|registerorjoindevices' })
            if ("$($dr.MfaToJoin)" -ne 'required' -and -not $caJoinMfa.Count) { Add-Rule 'DEVICE_JOIN_NO_MFA' 0 }
            if (-not (IsYes $dr.LapsEnabled)) { Add-Rule 'DEVICE_LAPS_OFF' 0 }
        }

        # ---- PIM activation settings (Entra ID P2) ----
        $isP2 = $org -and (IsYes $org.EntraIdP2)
        if ($isP2 -and (& $has $tp 'PimRoleSettings')) {
            $roleName = @{}
            foreach ($r in $rbac) { if ("$($r.RoleDefinitionId)") { $roleName["$($r.RoleDefinitionId)"] = "$($r.RoleDefinitionName)" } }
            $eligIds = @($eligible | ForEach-Object { "$($_.RoleDefinitionId)" } | Select-Object -Unique)
            $isPriv = { param($id) $privRoleIds -contains "$id" -or $privRoles -contains $roleName["$id"] }
            $pimRoles = @($tp.PimRoleSettings | Where-Object { $_ -and (& $isPriv $_.RoleDefinitionId) -and $eligIds -contains "$($_.RoleDefinitionId)" })
            $pimObj = { param($list, $detail) @($list | ForEach-Object { [pscustomobject]@{ Name = $(if ($roleName["$($_.RoleDefinitionId)"]) { $roleName["$($_.RoleDefinitionId)"] } else { "$($_.RoleDefinitionId)" }); Detail = (& $detail $_) } }) }
            $noMfa = @($pimRoles | Where-Object { -not (IsYes $_.MfaOnActivation) -and -not (IsYes $_.AuthContextOnActivation) })
            if ($noMfa.Count) { Add-Rule 'PIM_ACTIVATION_NO_MFA' $noMfa.Count '' (& $pimObj $noMfa { param($x) 'no MFA / authentication context on activation' }) }
            $top = @('62e90394-69f5-4237-9190-012177145e10', 'e8611ab8-c189-46e8-94e1-60213ab1f814')   # Global / Privileged Role Administrator
            $isTop = { param($id) $top -contains "$id" -or @('Global Administrator', 'Privileged Role Administrator') -contains $roleName["$id"] }
            $noAppr = @($pimRoles | Where-Object { (& $isTop $_.RoleDefinitionId) -and -not (IsYes $_.ApprovalRequired) })
            if ($noAppr.Count) { Add-Rule 'PIM_ACTIVATION_NO_APPROVAL' $noAppr.Count '' (& $pimObj $noAppr { param($x) 'no approval on activation' }) }
            $long = @($pimRoles | Where-Object { $t = try { [System.Xml.XmlConvert]::ToTimeSpan("$($_.MaxActivationDuration)") } catch { $null }; $t -and $t.TotalHours -gt 8 })
            if ($long.Count) { Add-Rule 'PIM_ACTIVATION_LONG' $long.Count '' (& $pimObj $long { param($x) "max $($x.MaxActivationDuration)" }) }
            $perm = @($tp.PimRoleSettings | Where-Object { $_ -and (& $isTop $_.RoleDefinitionId) -and (IsYes $_.PermanentActiveAllowed) })
            if ($perm.Count -and $eligIds.Count) { Add-Rule 'PIM_PERMANENT_ACTIVE_ALLOWED' $perm.Count '' (& $pimObj $perm { param($x) 'permanent active assignment allowed' }) }
        }

        # ---- Identity Protection: open risky users ----
        if (& $has $tp 'RiskyUsers') {
            if (IsYes $tp.RiskyUsers.Readable) {
                $open = @($tp.RiskyUsers.Open | Where-Object { $_ })
                if ($open.Count) {
                    $sev = if (@($open | Where-Object { "$($_.RiskLevel)" -eq 'high' -or "$($_.RiskState)" -eq 'confirmedCompromised' }).Count) { 'HIGH' } else { 'MEDIUM' }
                    Add-Rule 'RISKY_USERS_OPEN' $open.Count '' @($open | ForEach-Object { [pscustomobject]@{ Name = $_.UserPrincipalName; Detail = "$($_.RiskLevel) | $($_.RiskState) | $($_.Updated)" } }) -Severity $sev
                }
            }
            elseif ($isP2) { Add-Rule 'RISKY_USERS_NOT_READ' 0 }
        }

        # ---- access reviews (Entra ID P2 / ID Governance) ----
        if ($isP2 -and (& $has $tp 'AccessReviews')) {
            $liveReviews = @($tp.AccessReviews | Where-Object { $_ -and "$($_.Status)" -ne 'Completed' })
            $guestCount = @($users | Where-Object { "$($_.UserType)" -eq 'Guest' }).Count
            if ($guestCount -and -not @($liveReviews | Where-Object { IsYes $_.Guests }).Count) { Add-Rule 'ACCESS_REVIEW_GUESTS' $guestCount }
            if ($privAssign.Count -and -not @($liveReviews | Where-Object { IsYes $_.Roles }).Count) { Add-Rule 'ACCESS_REVIEW_ROLES' 0 }
        }

        # ---- Intune: compliance and device state ----
        if (& $has $tp 'Intune') {
            $it = $tp.Intune
            $devObj = { param($list) @($list | Where-Object { $_ } | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Detail = "$($_.OS) | $($_.User) | $($_.LastSync)" } }) }
            $nPol = @($it.CompliancePolicies | Where-Object { $_ }).Count
            if ((IsYes $it.CompliancePoliciesReadable) -and $nPol -eq 0 -and [int]"0$($it.ManagedDevices)" -gt 0) { Add-Rule 'INTUNE_NO_COMPLIANCE' ([int]"0$($it.ManagedDevices)") }
            if ($nPol -gt 0 -and $enabledFlows.Count -and -not @($enabledFlows | Where-Object { @($_.BuiltInControls) -contains 'compliantDevice' -or @($_.BuiltInControls) -contains 'domainJoinedDevice' }).Count) { Add-Rule 'CA_NO_COMPLIANT_DEVICE' $nPol }
            $ne = @($it.NotEncrypted | Where-Object { $_ })
            if ($ne.Count) { Add-Rule 'INTUNE_NOT_ENCRYPTED' $ne.Count '' (& $devObj $ne) }
            $nc = @($it.NonCompliant | Where-Object { $_ })
            if ($nc.Count) { Add-Rule 'INTUNE_NONCOMPLIANT' $nc.Count '' (& $devObj $nc) }
            $st = @($it.Stale90Days | Where-Object { $_ })
            if ($st.Count) { Add-Rule 'INTUNE_STALE' $st.Count '' (& $devObj $st) }
        }

        # ---- sync and partners ----
        if ($org -and (IsYes $org.OnPremisesSyncEnabled)) {
            $last = ConvertTo-SafeDateTime -Value $org.OnPremisesLastSyncDateTime
            if ($last -and $last -lt $now.AddDays(-3)) { Add-Rule 'SYNC_STALE' ([int]($now - $last).TotalDays) $last.ToString('yyyy-MM-dd HH:mm') }
        }
        if (& $has $tp 'Partners') {
            $gdap = @($tp.Partners.Gdap | Where-Object { $_ -and "$($_.Status)" -eq 'active' })
            $gdapGa = @($gdap | Where-Object { @($_.RoleIds) -contains '62e90394-69f5-4237-9190-012177145e10' })
            if ($gdapGa.Count) { Add-Rule 'PARTNER_GDAP_GA' $gdapGa.Count ((@($gdapGa | ForEach-Object { "$($_.Partner) ($($_.DisplayName))" })) -join ', ') @($gdapGa | ForEach-Object { [pscustomobject]@{ Name = $_.Partner; Detail = "$($_.DisplayName), ends $($_.EndDateTime)" } }) }
            $dap = @($tp.Partners.Dap | Where-Object { $_ })
            $partnerNames = @(@($gdap | ForEach-Object { "$($_.Partner)" }) + @($dap | ForEach-Object { "$($_.DisplayName)" }) | Where-Object { $_ } | Select-Object -Unique)
            if ($partnerNames.Count) {
                Add-Rule 'PARTNER_RELATIONSHIPS' $partnerNames.Count ($partnerNames -join ', ') @(
                    @($gdap | ForEach-Object { [pscustomobject]@{ Name = $_.Partner; Detail = "GDAP: $($_.DisplayName)" } }) +
                    @($dap  | ForEach-Object { [pscustomobject]@{ Name = $_.DisplayName; Detail = "Contract: $($_.ContractType)" } }))
            }
        }

        # ---- settings that could not be read ----
        $readErr = @($tp.ReadErrors | Where-Object { $_ })
        if ($readErr.Count) { Add-Rule 'READ_ERRORS' $readErr.Count ((@($readErr | ForEach-Object { "$($_.Setting)$(if ($_.Code) { " ($($_.Code))" })" })) -join ', ') @($readErr | ForEach-Object { [pscustomobject]@{ Name = $_.Setting; Detail = $_.Message } }) }
    }

    # ---- apps requesting highly privileged application permissions ----
    $dangerous = @('RoleManagement.ReadWrite.Directory','AppRoleAssignment.ReadWrite.All','Application.ReadWrite.All','Directory.ReadWrite.All',
                   'Domain.ReadWrite.All','Policy.ReadWrite.ConditionalAccess','Policy.ReadWrite.AuthenticationMethod','UserAuthenticationMethod.ReadWrite.All',
                   'User.ReadWrite.All','Group.ReadWrite.All','GroupMember.ReadWrite.All','Mail.ReadWrite','Mail.Send','Files.ReadWrite.All',
                   'Sites.FullControl.All','Sites.ReadWrite.All','PrivilegedAccess.ReadWrite.AzureADGroup','RoleManagement.ReadWrite.All',
                   'Organization.ReadWrite.All','IdentityRiskyUser.ReadWrite.All','Device.ReadWrite.All','full_access_as_app')
    $danger = @(foreach ($a in $apps) {
        $hits = @([regex]::Matches("$($a.ApiPermissionNames)", '([A-Za-z_.]+) \(Application\)') | ForEach-Object { $_.Groups[1].Value } | Where-Object { $dangerous -contains $_ } | Select-Object -Unique)
        if ($hits.Count) { [pscustomobject]@{ Name = $a.AppName; Detail = ($hits -join ', ') } }
    })
    if ($danger.Count) { Add-Rule 'APP_DANGEROUS_PERMISSIONS' $danger.Count '' $danger }

    $sevOrder = @{ CRITICAL = 0; HIGH = 1; MEDIUM = 2; INFO = 3 }
    $sorted = @($rows | Sort-Object @{ Expression = { $sevOrder["$($_.Severity)"] } }, AreaName, Title)

    [pscustomobject]@{
        Language     = $lang
        Config       = $cfg
        Tenant       = $tenant
        Improvements = $sorted
        AreaOrder    = @($cfg.Areas.Keys)
        ManualChecks = @(foreach ($m in @($cfg.ManualChecks)) { [pscustomobject]@{ Title = (Pick $m.Title); Why = (Pick $m.Why); Where = (Pick $m.Where) } })
        SevOrder     = @('CRITICAL', 'HIGH', 'MEDIUM', 'INFO')
    }
}
