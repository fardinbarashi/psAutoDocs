# Autodoc v1.0
function Get-AdFacts {
    <#
        Reads an export once and returns the figures the maps, the Excel
        dashboard and the Word summary share, so every output shows the same
        numbers. Cached per export folder for the length of the session.
        Every part is best effort: a dataset that is missing leaves its part
        $null and the outputs skip it.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [switch]$Refresh
    )

    if (-not $script:AdFactsCache) { $script:AdFactsCache = @{} }
    if (-not $Refresh -and $script:AdFactsCache.ContainsKey($SourceFolder)) { return $script:AdFactsCache[$SourceFolder] }

    $load = { param($n) @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName $n) }
    $s    = { param($o, $k) if ($null -eq $o) { '' } else { "$($o.$k)".Trim() } }
    $isYes = { param($v) "$v".Trim() -match '^(true|yes)$' }
    $inv  = [System.Globalization.CultureInfo]::InvariantCulture
    $parseDate = {
        param($v)
        $t = "$v".Trim()
        if (-not $t -or $t -match '^(none|never|n/a)$') { return $null }
        $d = [datetime]::MinValue
        foreach ($f in 'yyyy-MM-dd HH:mm:ss', 'yyyy-MM-dd HH:mm', 'yyyy-MM-dd', 'yyyy-MM-ddTHH:mm:ssZ', 'yyyy-MM-ddTHH:mm:ss') {
            if ([datetime]::TryParseExact($t, $f, $inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
        }
        if ([datetime]::TryParse($t, $inv, [System.Globalization.DateTimeStyles]::None, [ref]$d)) { return $d }
        $null
    }

    $privRoles = @(
        'Global Administrator', 'Privileged Role Administrator', 'Privileged Authentication Administrator',
        'Security Administrator', 'Conditional Access Administrator', 'Application Administrator',
        'Cloud Application Administrator', 'User Administrator', 'Exchange Administrator',
        'SharePoint Administrator', 'Intune Administrator', 'Hybrid Identity Administrator',
        'Domain Name Administrator', 'Authentication Administrator', 'Authentication Policy Administrator'
    )

    # ---- tenant ----
    $tenant = & $load 'TenantInformation' | Where-Object { $_.PSObject.Properties.Name -contains 'TenantId' } | Select-Object -First 1
    $tFile = Get-ChildItem -Path (Join-Path $SourceFolder 'rawDataJson') -Filter 'TenantInformation*.json' -ErrorAction SilentlyContinue |
        Where-Object { $_.Name -notlike 'TenantInformationDomain*' } | Select-Object -First 1
    $exportDate = ''
    if ($tFile -and $tFile.Name -match '(\d{4}-\d{2}-\d{2})') { $exportDate = $Matches[1] }
    if (-not $exportDate) { $exportDate = (Split-Path $SourceFolder -Leaf) }
    # "now" for sign-in ages: when the data was collected, not when the report runs
    $refDate = if ($tFile) { $tFile.LastWriteTime } else { Get-Date }

    $fT = [pscustomobject]@{
        Name       = $(if ($tenant -and "$($tenant.TenantName)") { "$($tenant.TenantName)" } else { 'Microsoft Entra ID' })
        Domain     = & $s $tenant 'PrimaryDomain'
        Id         = & $s $tenant 'TenantId'
        Env        = ("$(Get-TenantHybridLabel -Tenant $tenant)" -replace '^Environment:\s*', '')
        ExportDate = $exportDate
        Date       = (Get-Date -Format 'yyyy-MM-dd')
        Devices    = [int]('0' + ((& $s $tenant 'Devices') -replace '\D', ''))
        Raw        = $tenant
    }

    # ---- users ----
    $fU = $null
    $users = & $load 'UserInformation'
    if ($users.Count) {
        $reg = @{}; foreach ($r in (& $load 'UserRegistrationDetails')) { $reg["$($r.Id)"] = $r }
        $sig = @{}; foreach ($r in (& $load 'UserSignInActivity')) { $sig["$($r.Id)"] = $r }
        $members = 0; $guests = 0; $enabled = 0; $disabled = 0; $mfa = 0; $sspr = 0; $pwdOnly = 0; $noTitle = 0; $pwdNever = 0
        $d30 = 0; $d90 = 0; $d365 = 0; $over = 0; $never = 0; $sigKnown = 0
        $methods = @{}; $titles = @{}; $doms = @{}; $depts = @{}; $offices = @{}; $org = @{}
        foreach ($u in $users) {
            $isGuest = (& $s $u 'UserType') -eq 'Guest'
            if ($isGuest) { $guests++ } else { $members++ }
            if (& $isYes $u.AccountEnabled) { $enabled++ } else { $disabled++ }
            $id = "$($u.Id)"
            $r = $reg[$id]
            if (-not $isGuest -and $r) {
                if (& $isYes $r.IsMfaRegistered) { $mfa++ }
                if (& $isYes $r.IsSsprRegistered) { $sspr++ }
            }
            $ms = @((& $s $u 'AuthenticationMethods') -split '[;,]' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'Password' })
            foreach ($m in $ms) { $methods[$m] = 1 + [int]$methods[$m] }
            if (-not $isGuest -and $ms.Count -eq 0) { $pwdOnly++ }
            $jt = & $s $u 'JobTitle'
            if (-not $jt -or $jt -eq 'None') { $noTitle++ } else { $titles[$jt] = 1 + [int]$titles[$jt] }
            $upn = & $s $u 'UserPrincipalName'
            if ($upn -match '@(.+)$') { $dn = $Matches[1].ToLowerInvariant(); $doms[$dn] = 1 + [int]$doms[$dn] }
            if (-not $isGuest) {
                $dp = & $s $u 'Department'; $of = & $s $u 'OfficeLocation'
                if ($dp -eq 'None') { $dp = '' }; if ($of -eq 'None') { $of = '' }
                if (-not $dp) { $dp = '(no department)' }; if (-not $of) { $of = '(no office)' }
                $depts[$dp] = 1 + [int]$depts[$dp]; $offices[$of] = 1 + [int]$offices[$of]
                $k = "$dp`t$of"; $org[$k] = 1 + [int]$org[$k]
            }
            $si = $sig[$id]
            if ($si) {
                if (& $isYes $si.PasswordNeverExpires) { $pwdNever++ }
                if ("$($si.SignInActivityAvailable)" -ne 'False') {
                    $sigKnown++
                    $last = & $parseDate $si.LastSignIn
                    if (-not $last) { $never++ }
                    else {
                        $age = ($refDate - $last).TotalDays
                        if ($age -le 30) { $d30++ } elseif ($age -le 90) { $d90++ } elseif ($age -le 365) { $d365++ } else { $over++ }
                    }
                }
            }
        }
        $sorted = { param($h) @($h.GetEnumerator() | Sort-Object @{ e = { -$_.Value } }, Name | ForEach-Object { [pscustomobject]@{ Name = $_.Key; Count = [int]$_.Value } }) }
        $fU = [pscustomobject]@{
            Total = $users.Count; Members = $members; Guests = $guests; Enabled = $enabled; Disabled = $disabled
            Mfa = $mfa; Sspr = $sspr; PasswordOnly = $pwdOnly; PasswordNeverExpires = $pwdNever
            SignInKnown = $sigKnown; D30 = $d30; D90 = $d90; D365 = $d365; OverYear = $over; Never = $never
            Methods = & $sorted $methods; Titles = & $sorted $titles; NoTitle = $noTitle; Domains = & $sorted $doms
            Departments = & $sorted $depts; Offices = & $sorted $offices; Org = $org
            HasRegistration = ($reg.Count -gt 0); HasSignIn = ($sig.Count -gt 0)
        }
    }

    # ---- licences ----
    $fL = $null
    $skus = & $load 'LicensesInformation'
    if ($skus.Count) {
        $prod = @(); $free = @()
        foreach ($k in $skus) {
            $en = [int](& $s $k 'enabledUnits'); $co = [int](& $s $k 'consumedUnits')
            $cat = try { Get-LicenseSkuCategory -SkuPartNumber $k.skuPartNumber -EnabledUnits $en } catch { 'Purchased' }
            $o = [pscustomobject]@{
                Sku = "$($k.skuPartNumber)"; Name = (Get-AdProductName "$($k.skuPartNumber)"); Enabled = $en; Consumed = $co
                Free = [math]::Max(0, $en - $co); Util = $(if ($en -gt 0) { [math]::Round(100 * $co / $en) } else { 0 }); Status = "$($k.capabilityStatus)"
            }
            if ($cat -eq 'Purchased') { $prod += $o } else { $free += $o }
        }
        $prod = @($prod | Sort-Object @{ e = { -$_.Util } }, Name)
        $free = @($free | Sort-Object @{ e = { -$_.Consumed } })
        $fL = [pscustomobject]@{
            Products = $prod; FreeTrial = $free
            Units = [int](($prod | Measure-Object Enabled -Sum).Sum); Used = [int](($prod | Measure-Object Consumed -Sum).Sum)
            Near = @($prod | Where-Object { $_.Enabled -gt 0 -and (100 * $_.Free / $_.Enabled) -le 10 })
        }
    }

    # ---- groups ----
    $fG = $null
    $groups = & $load 'EntraGroups'
    if ($groups.Count) {
        $basic = & $load 'EntraGroupsBasicInfo' | Select-Object -First 1
        $owners = @{}; $noOwner = 0; $empty = 0; $roleAss = 0; $mail = 0; $vis = @{}; $cats = @{}; $cloud = 0; $onprem = 0
        $sizes = [ordered]@{ '0' = 0; '1-5' = 0; '6-10' = 0; '11-20' = 0; '21-50' = 0; '51-100' = 0; '100+' = 0 }
        foreach ($g in $groups) {
            $ow = @((& $s $g 'Owners') -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'None' })
            if ($ow.Count -eq 0) { $noOwner++ } else { foreach ($o in $ow) { $owners[$o] = 1 + [int]$owners[$o] } }
            $mc = 0; [void][int]::TryParse((& $s $g 'MemberCount'), [ref]$mc)
            if ($mc -eq 0) { $empty++; $sizes['0']++ } elseif ($mc -le 5) { $sizes['1-5']++ } elseif ($mc -le 10) { $sizes['6-10']++ } elseif ($mc -le 20) { $sizes['11-20']++ } elseif ($mc -le 50) { $sizes['21-50']++ } elseif ($mc -le 100) { $sizes['51-100']++ } else { $sizes['100+']++ }
            if (& $isYes $g.IsAssignableToRole) { $roleAss++ }
            if (& $isYes $g.MailEnabled) { $mail++ }
            $c = & $s $g 'GroupCategory'; if (-not $c) { $c = 'Other' }; $cats[$c] = 1 + [int]$cats[$c]
            if ($c -eq 'M365') { $v = (& $s $g 'Visibility') -creplace '([a-z])([A-Z])', '$1 $2'; if (-not $v -or $v -eq 'None') { $v = 'Not set' } elseif ($v.Length -gt 1) { $v = $v.Substring(0, 1) + $v.Substring(1).ToLowerInvariant() }; $vis[$v] = 1 + [int]$vis[$v] }
            if ((& $s $g 'Source') -match 'prem|AD|Synced') { $onprem++ } else { $cloud++ }
        }
        $ownerList = @($owners.GetEnumerator() | Sort-Object @{ e = { -$_.Value } }, Name | ForEach-Object { [pscustomobject]@{ Name = $_.Key; Count = [int]$_.Value } })
        $fG = [pscustomobject]@{
            Total = $groups.Count
            Security = $(if ($basic) { [int]$basic.SecurityGroups } else { [int]$cats['Security'] })
            M365 = $(if ($basic) { [int]$basic.M365Groups } else { [int]$cats['M365'] })
            Dynamic = $(if ($basic) { [int]$basic.DynamicGroups } else { [int]$cats['Dynamic'] })
            Other = [int]$cats['Other']
            Cloud = $(if ($basic) { [int]$basic.CloudGroups } else { $cloud }); OnPrem = $(if ($basic) { [int]$basic.OnPremisesGroups } else { $onprem })
            NoOwner = $noOwner; Owned = $groups.Count - $noOwner; Empty = $empty; RoleAssignable = $roleAss; MailEnabled = $mail
            Sizes = $sizes; Visibility = $vis; Owners = $ownerList
        }
    }

    # ---- conditional access ----
    $fCA = $null
    $caRaw = & $load 'ConditionalAccess' | Select-Object -First 1
    $pols = @(); if ($caRaw -and $caRaw.ConditionalAccessPolicies) { $pols = @($caRaw.ConditionalAccessPolicies | Where-Object { $_ -and "$($_.RecordType)" -ne 'NamedLocation' }) }
    if ($pols.Count) {
        $none = { param($v) $t = "$v".Trim(); (-not $t) -or $t -eq 'None' }
        $rows = foreach ($p in $pols) {
            $users = if ("$($p.IncludeUsersResolved)" -match '^All') { 'All users' }
                     elseif ("$($p.IncludeUsersRaw)" -match 'Guests') { 'Guest users' }
                     elseif (-not (& $none $p.IncludeRolesRaw)) { 'Directory roles' }
                     elseif (-not (& $none $p.IncludeGroupsResolved)) { "$($p.IncludeGroupsResolved)" }
                     elseif (-not (& $none $p.IncludeUsersResolved)) { "$($p.IncludeUsersResolved)" } else { '—' }
            if (-not (& $none $p.ExcludeUsersResolved) -or -not (& $none $p.ExcludeGroupsResolved) -or -not (& $none $p.ExcludeRolesResolved)) { $users += ' (with exclusions)' }
            $apps = if (-not (& $none $p.IncludeUserActionsRaw)) { "$($p.IncludeUserActionsRaw)" } else { "$($p.IncludeApplicationsResolved)" -replace '^All Cloud Apps$', 'All cloud apps' }
            $cond = @()
            if ("$($p.ClientAppTypes)" -match 'exchangeActiveSync|other') { $cond += 'Legacy clients' }
            if (-not (& $none $p.SignInRiskLevels)) { $cond += "Sign-in risk $($p.SignInRiskLevels)" }
            if (-not (& $none $p.UserRiskLevels)) { $cond += "User risk $($p.UserRiskLevels)" }
            if (-not (& $none $p.IncludePlatforms)) { $cond += "Platforms $($p.IncludePlatforms)" }
            if ("$($p.IncludeLocationsRaw)" -ne 'All' -and -not (& $none $p.IncludeLocationsResolved)) { $cond += "Locations $($p.IncludeLocationsResolved)" }
            elseif (-not (& $none $p.ExcludeLocationsResolved)) { $cond += "Except $($p.ExcludeLocationsResolved)" }
            if (-not (& $none $p.DeviceFilterRule)) { $cond += 'Device filter' }
            $grant = ("$($p.BuiltInControls)" -replace '^Grant:\s*', '' -replace 'Require multifactor authentication', 'Require MFA' -replace 'Require device to be marked as compliant', 'Compliant device')
            if (& $none $grant) { $grant = '' }
            if (-not (& $none $p.AuthenticationStrengthId) -and "$($p.AuthenticationStrengthResolved)") { $grant = "Strength: $($p.AuthenticationStrengthResolved)" }
            $sess = @()
            if (-not (& $none $p.SignInFrequencyValue)) { $sess += "Sign-in frequency $($p.SignInFrequencyValue) $($p.SignInFrequencyType)" }
            if (-not (& $none $p.PersistentBrowserMode)) { $sess += "Persistent browser $($p.PersistentBrowserMode)" }
            if ("$($p.AppEnforcedRestrictionsEnabled)" -match 'True') { $sess += 'App enforced restrictions' }
            if (-not (& $none $p.CloudAppSecurityType)) { $sess += 'App control' }
            if (-not $grant -and $sess.Count) { $grant = $sess -join ', ' } elseif ($sess.Count) { $grant += ' · ' + ($sess -join ', ') }
            if (-not $grant) { $grant = '—' }
            $state = switch -Regex ("$($p.State)") { '^enabled$' { 'Enabled' } 'Report' { 'Report-only' } default { 'Disabled' } }
            [pscustomobject]@{ Name = "$($p.DisplayName)"; State = $state; Users = $users; Apps = $apps; Conditions = $(if ($cond.Count) { $cond -join ', ' } else { '—' }); Grant = $grant; Raw = $p }
        }
        $rows = @($rows | Sort-Object @{ e = { switch ($_.State) { 'Enabled' { 0 } 'Report-only' { 1 } default { 2 } } } }, Name)
        $grantMfa = { param($p) "$($p.Raw.BuiltInControls)" -match 'multifactor' -or -not (& $none $p.Raw.AuthenticationStrengthId) }
        $check = {
            param($label, [scriptblock]$test)
            $hit = @($rows | Where-Object { & $test $_ })
            $state = if (@($hit | Where-Object State -eq 'Enabled').Count) { 'Enabled' } elseif (@($hit | Where-Object State -eq 'Report-only').Count) { 'Report-only' } else { 'None' }
            [pscustomobject]@{ Label = $label; State = $state }
        }
        $coverage = @(
            (& $check 'MFA for all users' { param($r) $r.Users -like 'All users*' -and $r.Apps -match 'All' -and (& $grantMfa $r) })
            (& $check 'Legacy authentication blocked' { param($r) $r.Conditions -match 'Legacy' -and "$($r.Raw.BuiltInControls)" -match 'Block' })
            (& $check 'MFA for guests' { param($r) ($r.Users -like 'Guest*' -or $r.Users -like 'All users*') -and (& $grantMfa $r) })
            (& $check 'MFA or compliant device for admins' { param($r) ($r.Users -like 'Directory roles*' -or $r.Users -like 'All users*') -and ((& $grantMfa $r) -or "$($r.Raw.BuiltInControls)" -match 'compliant') })
            (& $check 'Sign-in risk policy' { param($r) $r.Conditions -match 'Sign-in risk' })
            (& $check 'User risk policy' { param($r) $r.Conditions -match 'User risk' })
        )
        $fCA = [pscustomobject]@{
            Policies = $rows; Total = $rows.Count
            Enabled = @($rows | Where-Object State -eq 'Enabled').Count
            ReportOnly = @($rows | Where-Object State -eq 'Report-only').Count
            Disabled = @($rows | Where-Object State -eq 'Disabled').Count
            Coverage = $coverage
        }
    }

    # ---- app registrations ----
    $fA = $null
    $apps = & $load 'AppRegEnterpriseApps'
    if ($apps.Count) {
        $exp = @(); $soon = @(); $high = 0; $noOwn = 0; $multi = 0; $pub = 0; $graph = 0; $sec = 0; $cert = 0; $both = 0; $noCred = 0
        foreach ($a in $apps) {
            $owned = (& $s $a 'OwnerInfo') -notmatch 'Missing|^None$|^$'
            if (-not $owned) { $noOwn++ }
            if ((& $s $a 'SignInAudience') -ne 'AzureADMyOrg') { $multi++ }
            if (& $isYes $a.PublicClient) { $pub++ }
            if (& $isYes $a.UsesGraphPermissions) { $graph++ }
            $hs = & $isYes $a.HasSecrets; $hc = & $isYes $a.HasCertificates
            if ($hs) { $sec++ }; if ($hc) { $cert++ }; if ($hs -and $hc) { $both++ }; if (-not $hs -and -not $hc) { $noCred++ }
            $risk = try { (Get-AppRiskFinding -App $a).Risk } catch { '' }
            if ($risk -eq 'High') { $high++ }
            $near = & $parseDate $(if ((& $s $a 'NearestCredentialExpiry') -match '^\d') { $a.NearestCredentialExpiry } elseif ($hs) { $a.NearestSecretExpiry } else { $a.NearestCertificateExpiry })
            $item = [pscustomobject]@{ App = "$($a.AppName)"; Date = $(if ($near) { $near.ToString('yyyy-MM-dd') } else { '' }); When = $near; Owner = $owned; Permissions = [int]('0' + ((& $s $a 'ApiPermissionCount') -replace '\D', '')) }
            if (& $isYes $a.CredentialExpired) {
                # the expired date is the oldest one listed
                $all = @(("$($a.SecretExpiryDates); $($a.CertificateExpiryDates)") -split ';' | ForEach-Object { & $parseDate $_ } | Where-Object { $_ } | Sort-Object)
                if ($all.Count) { $item.When = $all[0]; $item.Date = $all[0].ToString('yyyy-MM-dd') }
                $exp += $item
            }
            elseif (& $isYes $a.CredentialExpiresWithin30Days) { $soon += $item }
        }
        $fA = [pscustomobject]@{
            Total = $apps.Count; SingleTenant = $apps.Count - $multi; MultiTenant = $multi; PublicClient = $pub; Graph = $graph
            NoOwner = $noOwn; HighRisk = $high; Secrets = $sec; Certificates = $cert; Both = $both; NoCredentials = $noCred
            Expired = @($exp | Sort-Object When); ExpiresSoon = @($soon | Sort-Object When)
        }
    }

    # ---- enterprise apps ----
    $fE = $null
    $eapps = & $load 'EnterpriseApps'
    if ($eapps.Count) {
        $ssoT = @{}; $used = 0; $dis = 0; $noOwn = 0; $req = 0; $own = 0; $ssoApps = @()
        foreach ($e in $eapps) {
            $t = & $s $e 'SSOType'
            if ((& $isYes $e.SSOConfigured)) {
                $lab = switch -Regex ($t) { 'saml' { 'SAML' } 'oidc|openid' { 'OpenID Connect' } 'password' { 'Password-based' } 'linked' { 'Linked' } default { $(if ($t) { $t } else { 'Other' }) } }
                $ssoT[$lab] = 1 + [int]$ssoT[$lab]
                $ssoApps += [pscustomobject]@{ Name = "$($e.AppName)"; Sso = $lab; Used = (& $isYes ("$($e.UsedWithin30Days)" -replace '\s.*$', '')) }
            }
            if ("$($e.UsedWithin30Days)" -match '^Yes') { $used++ }
            if (-not (& $isYes $e.AccountEnabled)) { $dis++ }
            if ((& $s $e 'OwnerInfo') -match 'Missing|^None$|^$') { $noOwn++ }
            if (& $isYes $e.AppRoleAssignmentRequired) { $req++ }
            if (& $isYes $e.HasAppRegistration) { $own++ }
        }
        $ssoN = [int](($ssoT.Values | Measure-Object -Sum).Sum)
        $fE = [pscustomobject]@{
            Total = $eapps.Count; Sso = $ssoN; SsoTypes = $ssoT; SsoApps = @($ssoApps | Sort-Object Name)
            Used30 = $used; Disabled = $dis; NoOwner = $noOwn; AssignmentRequired = $req; ThisOrg = $own; External = $eapps.Count - $own
        }
    }

    # ---- RBAC ----
    $fR = $null
    $rb = @(& $load 'RBAC' | Where-Object { "$($_.RecordType)" -in 'RoleAssignmentActive', 'RoleAssignmentEligible' })
    if ($rb.Count) {
        $as = foreach ($a in $rb) {
            $role = if ("$($a.RoleDefinitionName)".Trim()) { "$($a.RoleDefinitionName)".Trim() } else { '(unknown role)' }
            [pscustomobject]@{
                Role = $role; Principal = ("$($a.PrincipalDisplayName)" -replace '\s*<.*$', '').Trim(); Type = "$($a.PrincipalType)"
                Eligible = ("$($a.RecordType)" -eq 'RoleAssignmentEligible'); Privileged = ($privRoles -contains $role); ReadOnly = ($role -match 'Reader')
            }
        }
        $as = @($as)
        $catOf = {
            param($r)
            switch -Regex ($r) {
                'Conditional Access|Privileged Role|License|Authentication Policy' { return 'Access control' }
                'Security|Compliance|Purview|Attack|Information Protection' { return 'Security & Compliance' }
                'SharePoint|Teams|Exchange|Groups Admin|Skype|Yammer|Viva|Knowledge' { return 'Collaboration & Messaging' }
                'Intune|Device|Cloud PC|Windows' { return 'Device Management' }
                'Application|Power Platform|Dynamics|Fabric|Azure DevOps|B2C|Attribute' { return 'Applications & Platform' }
                'Helpdesk|Support|Reports|Message Center|Usage|Insights|Printer' { return 'Operations & Support' }
                default { return 'Identity & Access' }
            }
        }
        $roles = @($as | Group-Object Role | ForEach-Object {
            [pscustomobject]@{ Role = $_.Name; Active = @($_.Group | Where-Object { -not $_.Eligible }).Count; Eligible = @($_.Group | Where-Object Eligible).Count
                Privileged = ($privRoles -contains $_.Name); ReadOnly = ($_.Name -match 'Reader'); Category = (& $catOf $_.Name); Holders = $_.Group }
        } | Sort-Object @{ e = { -($_.Active + $_.Eligible) } }, Role)
        $priv = @($as | Where-Object Privileged)
        $fR = [pscustomobject]@{
            Assignments = $as; Total = $as.Count; Active = @($as | Where-Object { -not $_.Eligible }).Count; Eligible = @($as | Where-Object Eligible).Count
            Roles = $roles; Privileged = $priv
            PrivGroups = @($priv | Where-Object { $_.Type -eq 'Group' }); PrivApps = @($priv | Where-Object { $_.Type -eq 'ServicePrincipal' })
        }
    }

    # ---- domains ----
    $fD = $null
    $doms = & $load 'TenantInformationDomain'
    if ($doms.Count) {
        $userDom = @{}; if ($fU) { foreach ($x in $fU.Domains) { $userDom[$x.Name] = $x.Count } }
        $list = foreach ($d in $doms) {
            $n = "$($d.Domain)"
            $type = "$($d.Type)"; if (-not $type -or $type -eq 'None') { $type = 'None' }
            [pscustomobject]@{ Name = $n; Type = $type; Default = (& $isYes $d.IsDefault); Users = [int]$userDom[$n.ToLowerInvariant()] }
        }
        $list = @($list | Sort-Object @{ e = { -not $_.Default } }, @{ e = { -$_.Users } }, Name)
        $fD = [pscustomobject]@{ Domains = $list; Total = $list.Count
            Managed = @($list | Where-Object Type -eq 'Managed').Count; Federated = @($list | Where-Object Type -eq 'Federated').Count
            NoType = @($list | Where-Object Type -eq 'None').Count }
    }

    # ---- SSPR, devices, limits ----
    $fP = & $load 'PasswordReset' | Select-Object -First 1
    $tp = & $load 'TenantPolicies' | Select-Object -First 1
    $fI = $null
    if ($tp -and $tp.Intune -and "$($tp.Intune.DevicesReadable)" -eq 'True') {
        $fI = [pscustomobject]@{ Managed = [int]$tp.Intune.ManagedDevices; NotEncrypted = @($tp.Intune.NotEncrypted).Count
            NonCompliant = @($tp.Intune.NonCompliant).Count; Stale = @($tp.Intune.Stale90Days).Count; Policies = @($tp.Intune.CompliancePolicies).Count }
    }
    $fLIM = @(try { Get-EntraLimitStatus -SourceFolder $SourceFolder | ForEach-Object { $_ } } catch { })

    $facts = [pscustomobject]@{
        Tenant = $fT; Users = $fU; Licences = $fL; Groups = $fG; CA = $fCA; Apps = $fA; EntApps = $fE; Rbac = $fR; Domains = $fD
        Sspr = $fP; Intune = $fI; Limits = $fLIM; PrivilegedRoleNames = $privRoles
    }
    $script:AdFactsCache[$SourceFolder] = $facts
    $facts
}

function Get-AdGroupDeptFacts {
    <#
        The largest groups (by member rows in GroupMembers) and how their
        members spread over the departments. Separate from Get-AdFacts because
        GroupMembers can be very large and only one map needs it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFolder, [int]$Top = 10, [int]$MaxDepartments = 12)

    $rows = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'GroupMembers')
    if (-not $rows.Count) { return $null }
    $gTotal = @{}; $gDept = @{}; $deptTotal = @{}
    foreach ($r in $rows) {
        $g = "$($r.GroupDisplayName)"; $d = "$($r.Department)".Trim(); if (-not $d -or $d -eq 'None') { $d = '(no department)' }
        $gTotal[$g] = 1 + [int]$gTotal[$g]
        $k = "$g`t$d"; $gDept[$k] = 1 + [int]$gDept[$k]
        $deptTotal[$d] = 1 + [int]$deptTotal[$d]
    }
    $depts = @($deptTotal.GetEnumerator() | Sort-Object @{ e = { - [int]$_.Value } } | Select-Object -First $MaxDepartments | ForEach-Object { "$($_.Key)" } | Sort-Object)
    $topRows = @($gTotal.GetEnumerator() | Sort-Object @{ e = { - [int]$_.Value } }, @{ e = { "$($_.Key)" } } | Select-Object -First $Top | ForEach-Object {
        $name = "$($_.Key)"
        $cells = @(foreach ($d in $depts) { [int]$gDept["$name`t$d"] })
        [pscustomobject]@{ Name = $name; Total = [int]$_.Value; Cells = $cells }
    })
    $groupsWith = $gTotal
    [pscustomobject]@{ Departments = $depts; Groups = $topRows; GroupCount = $groupsWith.Count; Memberships = $rows.Count; DeptCount = $deptTotal.Count }
}
