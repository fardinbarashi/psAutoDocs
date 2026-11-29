function Export-OnPremAD {
    <#
        Active Directory: reads the forest and every domain in it with the
        ActiveDirectory module (RSAT). Read-only: only Get-* cmdlets.
        Datasets (one JSON / CSV / Excel file each):
          ADForest, ADDomains, ADDomainControllers, ADSites, ADSubnets,
          ADSiteLinks, ADTrusts, ADOUs, ADUsers, ADComputers, ADGroups,
          ADPrivilegedMembers, ADPasswordPolicies, ADGPOs, ADServiceAccounts,
          ADDnsZones
        -Server: a domain or domain controller to start from (empty = the
        domain of this computer). Each part has its own try/catch: a part that
        fails is reported with the reason and the other parts continue.
        Returns the number of parts that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string]$Server,
        [pscredential]$Credential
    )

    if (-not (Get-Module -ListAvailable -Name ActiveDirectory)) {
        Write-Host "ERROR: The ActiveDirectory module is not installed. Windows Server: Install-WindowsFeature RSAT-AD-PowerShell. Windows 10/11: Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0" -ForegroundColor Red
        return 1
    }
    try { Import-Module ActiveDirectory -ErrorAction Stop -WarningAction SilentlyContinue }
    catch { Write-Host "ERROR: The ActiveDirectory module could not be loaded: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red; return 1 }

    $failed = 0
    $base = @{ ErrorAction = 'Stop' }
    if ($Server) { $base.Server = $Server }
    if ($Credential) { $base.Credential = $Credential }

    # ---- forest and the domains in it ----
    try {
        Write-Host "Connecting to Active Directory$(if ($Server) { " ($Server)" })..." -ForegroundColor Yellow
        $forest = Get-ADForest @base
        $current = Get-ADDomain @base
    }
    catch {
        Write-Host "ERROR: Active Directory could not be read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red
        return 1
    }
    Write-Host "Connected to Active Directory. Forest: $($forest.Name)" -ForegroundColor DarkGreen

    $domains = [System.Collections.Generic.List[object]]::new()
    $q = @{}   # domain -> splat for queries in that domain
    foreach ($dn in @($forest.Domains)) {
        $p = @{ ErrorAction = 'Stop'; Server = $dn }
        if ($Server -and $dn -eq $current.DNSRoot) { $p.Server = $Server }
        if ($Credential) { $p.Credential = $Credential }
        try { $domains.Add((Get-ADDomain @p)); $q[$dn] = $p; Write-Host "  Domain: $dn" -ForegroundColor DarkGreen }
        catch { $failed++; Write-Host "ERROR: Domain $dn could not be read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    $rootQ = if ($q.ContainsKey($forest.RootDomain)) { $q[$forest.RootDomain] } else { $base }

    # ---- forest ----
    try {
        $schemaVersion = ''
        try { $rd = Get-ADRootDSE @rootQ; $schemaVersion = "$((Get-ADObject -Identity $rd.schemaNamingContext -Properties objectVersion @rootQ).objectVersion)" } catch { Write-Host "WARNING: Schema version not read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
        $recycle = ''
        try { $rb = Get-ADOptionalFeature -Filter "Name -eq 'Recycle Bin Feature'" @rootQ; $recycle = if (@($rb.EnabledScopes).Count) { 'Enabled' } else { 'Not enabled' } } catch { Write-Host "WARNING: Recycle Bin state not read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
        Write-OnPremDataset -BaseName 'ADForest' -Paths $Paths -Data @([pscustomobject]@{
                Name               = "$($forest.Name)"
                RootDomain         = "$($forest.RootDomain)"
                ForestMode         = "$($forest.ForestMode)"
                SchemaVersion      = $schemaVersion
                Domains            = (@($forest.Domains) -join '; ')
                Sites              = (@($forest.Sites) -join '; ')
                GlobalCatalogs     = (@($forest.GlobalCatalogs) -join '; ')
                SchemaMaster       = "$($forest.SchemaMaster)"
                DomainNamingMaster = "$($forest.DomainNamingMaster)"
                UPNSuffixes        = (@($forest.UPNSuffixes) -join '; ')
                SPNSuffixes        = (@($forest.SPNSuffixes) -join '; ')
                RecycleBin         = $recycle
            })
    }
    catch { $failed++; Write-Host "ERROR: Forest: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

    # ---- domains ----
    Write-OnPremDataset -BaseName 'ADDomains' -Paths $Paths -Data @(foreach ($d in $domains) {
            [pscustomobject]@{
                Domain                = "$($d.DNSRoot)"
                NetBIOSName           = "$($d.NetBIOSName)"
                DomainMode            = "$($d.DomainMode)"
                DistinguishedName     = "$($d.DistinguishedName)"
                DomainSID             = "$($d.DomainSID)"
                ParentDomain          = "$($d.ParentDomain)"
                ChildDomains          = (@($d.ChildDomains) -join '; ')
                PDCEmulator           = "$($d.PDCEmulator)"
                RIDMaster             = "$($d.RIDMaster)"
                InfrastructureMaster  = "$($d.InfrastructureMaster)"
                UsersContainer        = "$($d.UsersContainer)"
                ComputersContainer    = "$($d.ComputersContainer)"
            }
        })

    # ---- domain controllers ----
    $dcs = [System.Collections.Generic.List[object]]::new()
    foreach ($d in $domains) {
        $dq = $q["$($d.DNSRoot)"]
        try {
            foreach ($dc in @(Get-ADDomainController -Filter * @dq)) {
                $roles = @($dc.OperationMasterRoles) -join '; '
                $dcs.Add([pscustomobject]@{
                        Domain           = "$($d.DNSRoot)"
                        HostName         = "$($dc.HostName)"
                        Site             = "$($dc.Site)"
                        IPv4Address      = "$($dc.IPv4Address)"
                        OperatingSystem  = "$($dc.OperatingSystem)"
                        OSVersion        = "$($dc.OperatingSystemVersion)"
                        IsGlobalCatalog  = [bool]$dc.IsGlobalCatalog
                        IsReadOnly       = [bool]$dc.IsReadOnly
                        OperationMasterRoles = $roles
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Domain controllers in $($d.DNSRoot): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    Write-OnPremDataset -BaseName 'ADDomainControllers' -Paths $Paths -Data $dcs

    # ---- sites, subnets and site links ----
    try {
        $subnets = @(Get-ADReplicationSubnet -Filter * -Properties Description, Location @rootQ)
        $sites = @(Get-ADReplicationSite -Filter * -Properties Description, Location @rootQ)
        $links = @(Get-ADReplicationSiteLink -Filter * -Properties Description @rootQ)
        Write-OnPremDataset -BaseName 'ADSites' -Paths $Paths -Data @(foreach ($s in $sites) {
                $sn = @($subnets | Where-Object { "$($_.Site)" -eq "$($s.DistinguishedName)" } | ForEach-Object { "$($_.Name)" })
                [pscustomobject]@{
                    Name              = "$($s.Name)"
                    Description       = "$($s.Description)"
                    Location          = "$($s.Location)"
                    Subnets           = ($sn -join '; ')
                    SubnetCount       = $sn.Count
                    DomainControllers = (@($dcs | Where-Object { $_.Site -eq "$($s.Name)" } | ForEach-Object { $_.HostName }) -join '; ')
                }
            })
        Write-OnPremDataset -BaseName 'ADSubnets' -Paths $Paths -Data @(foreach ($n in $subnets) {
                [pscustomobject]@{ Name = "$($n.Name)"; Site = $(if ($n.Site) { (("$($n.Site)" -split ',')[0] -replace '^CN=', '') } else { '' }); Location = "$($n.Location)"; Description = "$($n.Description)" }
            })
        Write-OnPremDataset -BaseName 'ADSiteLinks' -Paths $Paths -Data @(foreach ($l in $links) {
                [pscustomobject]@{
                    Name                 = "$($l.Name)"
                    Cost                 = $l.Cost
                    ReplicationInterval  = $l.ReplicationFrequencyInMinutes
                    Sites                = (@($l.SitesIncluded | ForEach-Object { ("$_" -split ',')[0] -replace '^CN=', '' }) -join '; ')
                    Description          = "$($l.Description)"
                }
            })
    }
    catch { $failed++; Write-Host "ERROR: Sites and subnets: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

    # ---- trusts ----
    $trusts = [System.Collections.Generic.List[object]]::new()
    foreach ($d in $domains) {
        $dq = $q["$($d.DNSRoot)"]
        try {
            foreach ($t in @(Get-ADTrust -Filter * @dq)) {
                $trusts.Add([pscustomobject]@{
                        Domain                  = "$($d.DNSRoot)"
                        Target                  = "$($t.Target)"
                        Direction               = "$($t.Direction)"
                        TrustType               = "$($t.TrustType)"
                        ForestTransitive        = [bool]$t.ForestTransitive
                        IntraForest             = [bool]$t.IntraForest
                        SelectiveAuthentication = [bool]$t.SelectiveAuthentication
                        SIDFilteringQuarantined = [bool]$t.SIDFilteringQuarantined
                        Created                 = ConvertTo-OnPremDate $t.Created
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Trusts in $($d.DNSRoot): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    Write-OnPremDataset -BaseName 'ADTrusts' -Paths $Paths -Data $trusts

    # ---- OUs, users, computers, groups, privileged groups, password policies, GPOs, service accounts, DNS zones ----
    $ous = [System.Collections.Generic.List[object]]::new(); $users = [System.Collections.Generic.List[object]]::new()
    $computers = [System.Collections.Generic.List[object]]::new(); $groups = [System.Collections.Generic.List[object]]::new()
    $priv = [System.Collections.Generic.List[object]]::new(); $pwdPol = [System.Collections.Generic.List[object]]::new()
    $gpos = [System.Collections.Generic.List[object]]::new(); $svc = [System.Collections.Generic.List[object]]::new()
    $zones = [System.Collections.Generic.List[object]]::new()
    $di = 0
    foreach ($d in $domains) {
        $di++
        $dom = "$($d.DNSRoot)"; $qq = $q[$dom]
        Write-Host "Progress: domains $di of $($domains.Count) domains ($dom)"
        $gpLinks = @{}   # GPO guid -> link targets
        $addLinks = {
            param($target, $gpLink)
            foreach ($m in [regex]::Matches("$gpLink", '\{([0-9A-Fa-f-]{36})\}[^;]*;(\d)')) {
                $g = $m.Groups[1].Value.ToUpper()
                if (-not $gpLinks.ContainsKey($g)) { $gpLinks[$g] = [System.Collections.Generic.List[string]]::new() }
                $gpLinks[$g].Add("$target$(if ($m.Groups[2].Value -in '1', '3') { ' (link disabled)' })")
            }
        }
        try {
            $root = Get-ADObject -Identity $d.DistinguishedName -Properties gPLink @qq
            & $addLinks $dom $root.gPLink
            foreach ($o in @(Get-ADOrganizationalUnit -Filter * -Properties CanonicalName, Description, ProtectedFromAccidentalDeletion, gPLink, whenCreated @qq)) {
                & $addLinks "$($o.CanonicalName)" $o.gPLink
                $ous.Add([pscustomobject]@{
                        Domain            = $dom
                        Name              = "$($o.Name)"
                        CanonicalName     = "$($o.CanonicalName)"
                        DistinguishedName = "$($o.DistinguishedName)"
                        Description       = "$($o.Description)"
                        ProtectedFromAccidentalDeletion = [bool]$o.ProtectedFromAccidentalDeletion
                        LinkedGPOs        = [regex]::Matches("$($o.gPLink)", '\{[0-9A-Fa-f-]{36}\}').Count
                        Created           = ConvertTo-OnPremDate $o.whenCreated
                    })
            }
            # sites link GPOs too
            foreach ($s in @(Get-ADObject -SearchBase "CN=Sites,$((Get-ADRootDSE @qq).configurationNamingContext)" -Filter "objectClass -eq 'site'" -Properties gPLink @qq)) { & $addLinks "Site $($s.Name)" $s.gPLink }
        }
        catch { $failed++; Write-Host "ERROR: Organizational units in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        try {
            foreach ($u in @(Get-ADUser -Filter * -Properties DisplayName, UserPrincipalName, Enabled, LastLogonDate, PasswordLastSet, PasswordNeverExpires, whenCreated, Department, Title, Description, AdminCount, ServicePrincipalName @qq)) {
                $users.Add([pscustomobject]@{
                        Domain               = $dom
                        SamAccountName       = "$($u.SamAccountName)"
                        DisplayName          = "$($u.DisplayName)"
                        UserPrincipalName    = "$($u.UserPrincipalName)"
                        Enabled              = [bool]$u.Enabled
                        LastLogonDate        = ConvertTo-OnPremDate $u.LastLogonDate
                        PasswordLastSet      = ConvertTo-OnPremDate $u.PasswordLastSet
                        PasswordNeverExpires = [bool]$u.PasswordNeverExpires
                        Department           = "$($u.Department)"
                        Title                = "$($u.Title)"
                        Description          = "$($u.Description)"
                        AdminCount           = $(if ($u.AdminCount) { [int]$u.AdminCount } else { 0 })
                        HasSPN               = [bool](@($u.ServicePrincipalName).Count)
                        Created              = ConvertTo-OnPremDate $u.whenCreated
                        DistinguishedName    = "$($u.DistinguishedName)"
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Users in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        try {
            foreach ($c in @(Get-ADComputer -Filter * -Properties DNSHostName, OperatingSystem, OperatingSystemVersion, Enabled, LastLogonDate, IPv4Address, whenCreated, Description @qq)) {
                $computers.Add([pscustomobject]@{
                        Domain                 = $dom
                        Name                   = "$($c.Name)"
                        DNSHostName            = "$($c.DNSHostName)"
                        OperatingSystem        = "$($c.OperatingSystem)"
                        OperatingSystemVersion = "$($c.OperatingSystemVersion)"
                        Enabled                = [bool]$c.Enabled
                        LastLogonDate          = ConvertTo-OnPremDate $c.LastLogonDate
                        IPv4Address            = "$($c.IPv4Address)"
                        Description            = "$($c.Description)"
                        Created                = ConvertTo-OnPremDate $c.whenCreated
                        DistinguishedName      = "$($c.DistinguishedName)"
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Computers in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        try {
            foreach ($g in @(Get-ADGroup -Filter * -Properties member, Description, ManagedBy, whenCreated, mail @qq)) {
                $groups.Add([pscustomobject]@{
                        Domain            = $dom
                        Name              = "$($g.Name)"
                        SamAccountName    = "$($g.SamAccountName)"
                        GroupScope        = "$($g.GroupScope)"
                        GroupCategory     = "$($g.GroupCategory)"
                        MemberCount       = @($g.member).Count
                        Mail              = "$($g.mail)"
                        ManagedBy         = $(if ($g.ManagedBy) { ("$($g.ManagedBy)" -split ',')[0] -replace '^CN=', '' } else { '' })
                        Description       = "$($g.Description)"
                        Created           = ConvertTo-OnPremDate $g.whenCreated
                        DistinguishedName = "$($g.DistinguishedName)"
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Groups in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        # privileged groups by well-known SID (language independent)
        $sids = [ordered]@{ "$($d.DomainSID)-512" = 'Domain Admins'; "$($d.DomainSID)-520" = 'Group Policy Creator Owners'; "$($d.DomainSID)-525" = 'Protected Users'; "$($d.DomainSID)-526" = 'Key Admins'
            'S-1-5-32-544' = 'Administrators'; 'S-1-5-32-548' = 'Account Operators'; 'S-1-5-32-549' = 'Server Operators'; 'S-1-5-32-550' = 'Print Operators'; 'S-1-5-32-551' = 'Backup Operators' }
        if ($dom -eq "$($forest.RootDomain)") { $sids["$($d.DomainSID)-518"] = 'Schema Admins'; $sids["$($d.DomainSID)-519"] = 'Enterprise Admins'; $sids["$($d.DomainSID)-527"] = 'Enterprise Key Admins' }
        foreach ($sid in $sids.Keys) {
            try {
                $grp = Get-ADGroup -Identity $sid @qq
                $mem = @(Get-ADGroupMember -Identity $grp @qq)
                if (-not $mem.Count) { $priv.Add([pscustomobject]@{ Domain = $dom; Group = "$($grp.Name)"; WellKnownName = $sids[$sid]; Member = ''; MemberSamAccountName = ''; MemberType = '' }) }
                foreach ($m in $mem) { $priv.Add([pscustomobject]@{ Domain = $dom; Group = "$($grp.Name)"; WellKnownName = $sids[$sid]; Member = "$($m.Name)"; MemberSamAccountName = "$($m.SamAccountName)"; MemberType = "$($m.objectClass)" }) }
            }
            catch { Write-Host "WARNING: Group $($sids[$sid]) in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
        }
        $dns = { param($t) $s = "$t"; if ($s -match '^(\d+)\.(\d+):(\d+):(\d+)') { "$($Matches[1]) d $($Matches[2]) h" } elseif ($s -match '^(\d+):(\d+):(\d+)$') { "$([int]$Matches[1]) h $([int]$Matches[2]) min" } else { $s } }
        try {
            $dp = Get-ADDefaultDomainPasswordPolicy @qq
            $pwdPol.Add([pscustomobject]@{
                    Domain = $dom; Name = 'Default Domain Policy'; Type = 'Default'; AppliesTo = $dom; Precedence = ''
                    MinPasswordLength = $dp.MinPasswordLength; PasswordHistoryCount = $dp.PasswordHistoryCount; ComplexityEnabled = [bool]$dp.ComplexityEnabled
                    ReversibleEncryptionEnabled = [bool]$dp.ReversibleEncryptionEnabled; MaxPasswordAge = (& $dns $dp.MaxPasswordAge); MinPasswordAge = (& $dns $dp.MinPasswordAge)
                    LockoutThreshold = $dp.LockoutThreshold; LockoutDuration = (& $dns $dp.LockoutDuration); LockoutObservationWindow = (& $dns $dp.LockoutObservationWindow)
                })
            foreach ($f in @(Get-ADFineGrainedPasswordPolicy -Filter * @qq)) {
                $pwdPol.Add([pscustomobject]@{
                        Domain = $dom; Name = "$($f.Name)"; Type = 'Fine-grained'; AppliesTo = (@($f.AppliesTo | ForEach-Object { ("$_" -split ',')[0] -replace '^CN=', '' }) -join '; '); Precedence = $f.Precedence
                        MinPasswordLength = $f.MinPasswordLength; PasswordHistoryCount = $f.PasswordHistoryCount; ComplexityEnabled = [bool]$f.ComplexityEnabled
                        ReversibleEncryptionEnabled = [bool]$f.ReversibleEncryptionEnabled; MaxPasswordAge = (& $dns $f.MaxPasswordAge); MinPasswordAge = (& $dns $f.MinPasswordAge)
                        LockoutThreshold = $f.LockoutThreshold; LockoutDuration = (& $dns $f.LockoutDuration); LockoutObservationWindow = (& $dns $f.LockoutObservationWindow)
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Password policies in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        try {
            foreach ($g in @(Get-ADObject -SearchBase "CN=Policies,CN=System,$($d.DistinguishedName)" -SearchScope OneLevel -Filter "objectClass -eq 'groupPolicyContainer'" -Properties displayName, whenCreated, whenChanged, flags, gPCWQLFilter, versionNumber @qq)) {
                $guid = ("$($g.Name)").Trim('{', '}').ToUpper()
                $state = switch ([int]$g.flags) { 0 { 'All settings enabled' } 1 { 'User settings disabled' } 2 { 'Computer settings disabled' } 3 { 'All settings disabled' } default { "$($g.flags)" } }
                $links = if ($gpLinks.ContainsKey($guid)) { @($gpLinks[$guid]) } else { @() }
                $gpos.Add([pscustomobject]@{
                        Domain    = $dom
                        Name      = "$($g.displayName)"
                        Id        = $guid
                        Status    = $state
                        WmiFilter = $(if ($g.gPCWQLFilter) { 'Yes' } else { '' })
                        LinkCount = $links.Count
                        LinkedTo  = ($links -join '; ')
                        Created   = ConvertTo-OnPremDate $g.whenCreated
                        Modified  = ConvertTo-OnPremDate $g.whenChanged
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Group Policy objects in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        try {
            foreach ($a in @(Get-ADServiceAccount -Filter * -Properties Enabled, HostComputers, PrincipalsAllowedToRetrieveManagedPassword, ServicePrincipalNames, whenCreated, Description @qq)) {
                $svc.Add([pscustomobject]@{
                        Domain           = $dom
                        Name             = "$($a.Name)"
                        SamAccountName   = "$($a.SamAccountName)"
                        Type             = $(if ("$($a.ObjectClass)" -eq 'msDS-GroupManagedServiceAccount') { 'gMSA' } elseif ("$($a.ObjectClass)" -eq 'msDS-DelegatedManagedServiceAccount') { 'dMSA' } else { 'sMSA' })
                        Enabled          = [bool]$a.Enabled
                        HostComputers    = (@($a.HostComputers | ForEach-Object { ("$_" -split ',')[0] -replace '^CN=', '' }) -join '; ')
                        AllowedToRetrievePassword = (@($a.PrincipalsAllowedToRetrieveManagedPassword | ForEach-Object { ("$_" -split ',')[0] -replace '^CN=', '' }) -join '; ')
                        ServicePrincipalNames = (@($a.ServicePrincipalNames) -join '; ')
                        Description      = "$($a.Description)"
                        Created          = ConvertTo-OnPremDate $a.whenCreated
                    })
            }
        }
        catch { $failed++; Write-Host "ERROR: Managed service accounts in $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }

        # AD-integrated DNS zones: DomainDnsZones, ForestDnsZones (root domain) and the legacy System container
        $parts = @(@("DC=DomainDnsZones,$($d.DistinguishedName)", 'DomainDnsZones'), @("CN=MicrosoftDNS,CN=System,$($d.DistinguishedName)", 'Domain (legacy)'))
        if ($dom -eq "$($forest.RootDomain)") { $parts += , @("DC=ForestDnsZones,$($d.DistinguishedName)", 'ForestDnsZones') }
        foreach ($pt in $parts) {
            try {
                foreach ($z in @(Get-ADObject -SearchBase $pt[0] -Filter "objectClass -eq 'dnsZone'" -Properties whenCreated, whenChanged @qq)) {
                    if ("$($z.Name)" -in 'RootDNSServers', '..TrustAnchors') { continue }
                    $zones.Add([pscustomobject]@{ Domain = $dom; Zone = "$($z.Name)"; Partition = $pt[1]; Reverse = ("$($z.Name)" -like '*.arpa'); Created = ConvertTo-OnPremDate $z.whenCreated; Modified = ConvertTo-OnPremDate $z.whenChanged })
                }
            }
            catch { Write-Host "WARNING: DNS zones in $($pt[1]) of $($dom): $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
        }
    }
    Write-OnPremDataset -BaseName 'ADOUs' -Paths $Paths -Data $ous
    Write-OnPremDataset -BaseName 'ADUsers' -Paths $Paths -Data $users
    Write-OnPremDataset -BaseName 'ADComputers' -Paths $Paths -Data $computers
    Write-OnPremDataset -BaseName 'ADGroups' -Paths $Paths -Data $groups
    Write-OnPremDataset -BaseName 'ADPrivilegedMembers' -Paths $Paths -Data $priv
    Write-OnPremDataset -BaseName 'ADPasswordPolicies' -Paths $Paths -Data $pwdPol
    Write-OnPremDataset -BaseName 'ADGPOs' -Paths $Paths -Data $gpos
    Write-OnPremDataset -BaseName 'ADServiceAccounts' -Paths $Paths -Data $svc
    Write-OnPremDataset -BaseName 'ADDnsZones' -Paths $Paths -Data $zones
    $failed
}
