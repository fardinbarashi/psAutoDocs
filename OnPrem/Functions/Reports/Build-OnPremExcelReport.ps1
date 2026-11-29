function Build-OnPremExcelReport {
    <#
        KPI workbook of one on-premises area (ImportExcel): a Dashboard with
        the key figures and a list of the sheets, then one sheet per subject
        with an Excel table (filter, sort). Only subjects with data get a sheet.
        -Area AD = Active Directory, Servers = Windows servers, DHCP, DNS, AD FS, IIS and
        WAP, SharePoint = SharePoint Server. Facts only.
        Writes <export>\Report\excelkpi\<area> KPI <stamp>.xlsx.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFolder, [ValidateSet('AD', 'Servers', 'SharePoint')][string]$Area = 'AD')

    if (-not (Get-Command -Name Export-Excel -ErrorAction SilentlyContinue)) {
        try { Import-Module ImportExcel -ErrorAction Stop }
        catch { throw "The ImportExcel module is needed for the Excel workbook: $(Get-AutodocErrorDetail $_)" }
    }
    $d = Get-OnPremReportData -SourceFolder $SourceFolder
    $areaName = Get-OnPremAreaName -Area $Area
    $partsOf = @{ AD = @('AD'); Servers = @('Server', 'Dhcp', 'Dns', 'Adfs', 'Iis', 'Wap'); SharePoint = @('SharePoint') }
    $yn = { param($v) Format-OnPremYesNo $v }
    $num = { param($v) if ("$v" -match '^-?\d+(\.\d+)?$') { [double]$v } else { "$v" } }

    # one entry per sheet: title, subtitle, rows (dataset), columns @(header, property or scriptblock), widths
    $specs = [System.Collections.Generic.List[object]]::new()
    $add = { param($Title, $Sub, $Rows, $Cols, $Widths, $Part) if (@($Rows).Count) { $specs.Add([pscustomobject]@{ Title = $Title; Sub = $Sub; Rows = @($Rows); Cols = $Cols; Widths = $Widths; Part = $Part }) } }
    if ($d.HasAD) {
        & $add 'Domains' 'The domains in the forest with functional level and operations masters' $d.ADDomains @(
            @('Domain', 'Domain'), @('NetBIOS', 'NetBIOSName'), @('Functional level', 'DomainMode'), @('Parent', 'ParentDomain'), @('PDC emulator', 'PDCEmulator'), @('RID master', 'RIDMaster'), @('Infrastructure master', 'InfrastructureMaster'), @('Domain SID', 'DomainSID')) @(26, 12, 20, 22, 28, 28, 28, 30) 'AD'
        & $add 'Domain controllers' 'Every domain controller with site, address, operating system and roles' $d.ADDomainControllers @(
            @('Name', 'HostName'), @('Domain', 'Domain'), @('Site', 'Site'), @('IP address', 'IPv4Address'), @('Operating system', 'OperatingSystem'), @('OS version', 'OSVersion'), @('Global catalog', { & $yn $_.IsGlobalCatalog }), @('Read-only', { & $yn $_.IsReadOnly }), @('FSMO roles', 'OperationMasterRoles')) @(30, 24, 16, 14, 30, 14, 14, 11, 50) 'AD'
        & $add 'Sites' 'Sites with subnets and domain controllers' $d.ADSites @(@('Site', 'Name'), @('Subnets', 'Subnets'), @('Subnet count', { [int]$_.SubnetCount }), @('Domain controllers', 'DomainControllers'), @('Description', 'Description'), @('Location', 'Location')) @(20, 40, 12, 50, 30, 20) 'AD'
        & $add 'Site links' 'Replication between the sites' $d.ADSiteLinks @(@('Site link', 'Name'), @('Replication cost', { & $num $_.Cost }), @('Replication interval (min)', { & $num $_.ReplicationInterval }), @('Sites', 'Sites'), @('Description', 'Description')) @(28, 10, 14, 50, 30) 'AD'
        & $add 'Subnets' 'Subnets and their sites' $d.ADSubnets @(@('Subnet', 'Name'), @('Site', 'Site'), @('Location', 'Location'), @('Description', 'Description')) @(20, 20, 24, 40) 'AD'
        & $add 'Trusts' 'Trusts registered in each domain' $d.ADTrusts @(@('Domain', 'Domain'), @('Target', 'Target'), @('Direction', 'Direction'), @('Type', 'TrustType'), @('Forest trust', { & $yn $_.ForestTransitive }), @('Within the forest', { & $yn $_.IntraForest }), @('Selective authentication', { & $yn $_.SelectiveAuthentication }), @('SID filtering', { & $yn $_.SIDFilteringQuarantined }), @('Created', 'Created')) @(26, 28, 14, 12, 12, 14, 18, 12, 18) 'AD'
        & $add 'Organizational units' 'Every OU with linked Group Policy objects and protection' $d.ADOUs @(@('OU', 'CanonicalName'), @('Domain', 'Domain'), @('Linked GPOs', { [int]$_.LinkedGPOs }), @('Protected', { & $yn $_.ProtectedFromAccidentalDeletion }), @('Description', 'Description'), @('Created', 'Created')) @(60, 24, 12, 11, 40, 18) 'AD'
        & $add 'Users' 'Every user account; last logon is lastLogonTimestamp (up to 14 days behind)' $d.ADUsers @(
            @('Account', 'SamAccountName'), @('Display name', 'DisplayName'), @('UPN', 'UserPrincipalName'), @('Domain', 'Domain'), @('Enabled', { & $yn $_.Enabled }), @('Last logon', 'LastLogonDate'), @('Password last set', 'PasswordLastSet'),
            @('Password never expires', { & $yn $_.PasswordNeverExpires }), @('adminCount', { [int]"0$($_.AdminCount)" }), @('SPN', { & $yn $_.HasSPN }), @('Department', 'Department'), @('Title', 'Title'), @('Created', 'Created')) @(20, 26, 34, 22, 9, 17, 17, 12, 11, 7, 18, 18, 17) 'AD'
        $os = @($d.ADComputers | Group-Object { if ("$($_.OperatingSystem)") { "$($_.OperatingSystem)" } else { '(none)' } } | Sort-Object Count -Descending | ForEach-Object { [pscustomobject]@{ OS = $_.Name; Enabled = @($_.Group | Where-Object { "$($_.Enabled)" -eq 'True' }).Count; Total = $_.Count } })
        & $add 'Computers by OS' 'Computer accounts per operating system' $os @(@('Operating system', 'OS'), @('Enabled', { [int]$_.Enabled }), @('Total', { [int]$_.Total })) @(44, 12, 12) 'AD'
        & $add 'Computers' 'Every computer account' $d.ADComputers @(@('Name', 'Name'), @('DNS name', 'DNSHostName'), @('Domain', 'Domain'), @('Operating system', 'OperatingSystem'), @('OS version', 'OperatingSystemVersion'), @('Enabled', { & $yn $_.Enabled }), @('Last logon', 'LastLogonDate'), @('IP address', 'IPv4Address'), @('Created', 'Created')) @(18, 32, 22, 30, 16, 9, 17, 14, 17) 'AD'
        & $add 'Groups' 'Every group with scope, type and the number of direct members' $d.ADGroups @(@('Group', 'Name'), @('Domain', 'Domain'), @('Scope', 'GroupScope'), @('Type', 'GroupCategory'), @('Direct members', { [int]$_.MemberCount }), @('Mail', 'Mail'), @('Managed by', 'ManagedBy'), @('Description', 'Description'), @('Created', 'Created')) @(32, 22, 12, 13, 14, 26, 22, 36, 17) 'AD'
        & $add 'Privileged groups' 'Direct members of the built-in administrative groups (well-known SIDs)' $d.ADPrivilegedMembers @(@('Group', 'Group'), @('Domain', 'Domain'), @('Member', 'Member'), @('Account', 'MemberSamAccountName'), @('Member type', 'MemberType')) @(28, 24, 32, 24, 14) 'AD'
        & $add 'Password policies' 'Default domain policy and fine-grained password policies' $d.ADPasswordPolicies @(
            @('Policy', 'Name'), @('Domain', 'Domain'), @('Type', 'Type'), @('Applies to', 'AppliesTo'), @('Precedence', 'Precedence'), @('Min length', { & $num $_.MinPasswordLength }), @('History', { & $num $_.PasswordHistoryCount }), @('Complexity', { & $yn $_.ComplexityEnabled }),
            @('Reversible encryption', { & $yn $_.ReversibleEncryptionEnabled }), @('Max age', 'MaxPasswordAge'), @('Min age', 'MinPasswordAge'), @('Lockout threshold', { & $num $_.LockoutThreshold }), @('Lockout duration', 'LockoutDuration'), @('Observation window', 'LockoutObservationWindow')) @(24, 22, 13, 28, 11, 10, 9, 11, 12, 11, 10, 12, 14, 14) 'AD'
        & $add 'Group Policy' 'Group Policy objects with status and where they are linked' $d.ADGPOs @(@('GPO', 'Name'), @('Domain', 'Domain'), @('Status', 'Status'), @('WMI filter', 'WmiFilter'), @('Links', { [int]$_.LinkCount }), @('Linked to', 'LinkedTo'), @('Created', 'Created'), @('Modified', 'Modified'), @('Id', 'Id')) @(36, 22, 24, 10, 8, 60, 17, 17, 38) 'AD'
        & $add 'Service accounts' 'Managed service accounts (gMSA, sMSA, dMSA)' $d.ADServiceAccounts @(@('Account', 'Name'), @('Domain', 'Domain'), @('Type', 'Type'), @('Enabled', { & $yn $_.Enabled }), @('Allowed to retrieve the password', 'AllowedToRetrievePassword'), @('Host computers', 'HostComputers'), @('SPNs', 'ServicePrincipalNames'), @('Created', 'Created')) @(24, 22, 8, 9, 34, 26, 40, 17) 'AD'
        & $add 'DNS zones' 'AD-integrated DNS zones' $d.ADDnsZones @(@('Zone', 'Zone'), @('Domain', 'Domain'), @('Partition', 'Partition'), @('Reverse', { & $yn $_.Reverse }), @('Created', 'Created'), @('Modified', 'Modified')) @(36, 24, 18, 9, 17, 17) 'AD'
    }
    if ($d.HasServer) {
        $diskOf = { param($cn) @($d.ServerDisks | Where-Object { "$($_.ComputerName)" -eq $cn }) }
        & $add 'Servers' 'Each server with operating system, hardware and role' $d.ServerInfo @(
            @('Server', 'ComputerName'), @('FQDN', 'Fqdn'), @('Domain role', 'DomainRole'), @('Operating system', 'OperatingSystem'), @('Version', 'Version'), @('Installed', 'InstallDate'), @('Last boot', 'LastBootUpTime'),
            @('Manufacturer', 'Manufacturer'), @('Model', 'Model'), @('Serial number', 'SerialNumber'), @('Processor', 'Processor'), @('Logical processors', { [int]$_.LogicalProcessors }), @('Memory (GB)', { & $num $_.MemoryGB }),
            @('Disk size (GB)', { [math]::Round((& $diskOf "$($_.ComputerName)" | Measure-Object -Property SizeGB -Sum).Sum, 1) }), @('Disk free (GB)', { [math]::Round((& $diskOf "$($_.ComputerName)" | Measure-Object -Property FreeGB -Sum).Sum, 1) }), @('Time zone', 'TimeZone')) @(16, 30, 18, 34, 14, 17, 17, 18, 18, 18, 36, 11, 11, 12, 12, 30) 'Server'
        & $add 'Disks' 'Local disks per server' $d.ServerDisks @(@('Server', 'ComputerName'), @('Drive', 'Drive'), @('Label', 'Label'), @('File system', 'FileSystem'), @('Size (GB)', { & $num $_.SizeGB }), @('Free (GB)', { & $num $_.FreeGB })) @(16, 8, 20, 12, 12, 12) 'Server'
        & $add 'Network' 'Network adapters per server' $d.ServerNetwork @(@('Server', 'ComputerName'), @('Adapter', 'Adapter'), @('IP address', 'IPAddress'), @('Subnet mask', 'Subnet'), @('Gateway', 'Gateway'), @('DNS servers', 'DnsServers'), @('DHCP', { & $yn $_.DhcpEnabled }), @('MAC', 'MacAddress')) @(16, 34, 30, 22, 16, 28, 8, 18) 'Server'
        & $add 'Roles and features' 'Installed roles, role services and features per server' $d.ServerRoles @(@('Server', 'ComputerName'), @('Role or feature', 'Name'), @('Id', { [int]$_.Id }), @('Parent id', { [int]$_.ParentId })) @(16, 50, 8, 10) 'Server'
        & $add 'Services' 'Services that start automatically or were running' $d.ServerServices @(@('Server', 'ComputerName'), @('Service', 'DisplayName'), @('Name', 'Name'), @('Start mode', 'StartMode'), @('State', 'State'), @('Account', 'Account')) @(16, 44, 24, 12, 11, 30) 'Server'
        & $add 'Updates' 'Installed updates per server' $d.ServerUpdates @(@('Server', 'ComputerName'), @('Update', 'HotFixId'), @('Type', 'Description'), @('Installed', 'InstalledOn'), @('Installed by', 'InstalledBy')) @(16, 14, 22, 17, 30) 'Server'
        & $add 'Shares' 'Shared folders per server' $d.ServerShares @(@('Server', 'ComputerName'), @('Share', 'Name'), @('Path', 'Path'), @('Description', 'Description'), @('Administrative', { & $yn $_.Special })) @(16, 18, 40, 30, 14) 'Server'
        & $add 'Local administrators' 'Members of the local Administrators group per server' $d.ServerLocalAdmins @(@('Server', 'ComputerName'), @('Member', 'Member'), @('Type', 'ObjectClass'), @('Source', 'Source')) @(16, 40, 12, 18) 'Server'
        & $add 'Installed programs' 'Programs per server (uninstall keys in the registry)' $d.ServerSoftware @(@('Server', 'ComputerName'), @('Program', 'Name'), @('Version', 'Version'), @('Publisher', 'Publisher'), @('Installed', 'InstallDate')) @(16, 50, 18, 30, 12) 'Server'
    }
    if ($d.HasAdfs) {
        & $add 'AD FS' 'Federation service properties per AD FS server' $d.AdfsFarm @(
            @('Server', 'ComputerName'), @('Federation service', 'FederationServiceName'), @('Display name', 'DisplayName'), @('Identifier', 'Identifier'), @('Farm behavior level', 'FarmBehaviorLevel'), @('Service account', 'ServiceAccount'),
            @('HTTPS port', { & $num $_.HttpsPort }), @('Automatic certificate rollover', { & $yn $_.AutoCertificateRollover }), @('Extranet lockout', { & $yn $_.ExtranetLockoutEnabled }), @('Lockout threshold', { & $num $_.ExtranetLockoutThreshold }),
            @('IdP-initiated sign-on page', { & $yn $_.IdpInitiatedSignonPage }), @('SSO lifetime (min)', { & $num $_.SsoLifetimeMinutes }), @('Audit level', 'AuditLevel'), @('Operating system', 'OperatingSystem')) @(16, 26, 20, 40, 12, 26, 10, 14, 12, 12, 14, 12, 12, 34) 'Adfs'
        & $add 'AD FS servers' 'Servers in the AD FS farm' $d.AdfsNodes @(@('Read from', 'ComputerName'), @('Server', 'Server'), @('Behavior level', 'BehaviorLevel'), @('Last heartbeat', 'LastHeartbeat')) @(16, 34, 14, 18) 'Adfs'
        & $add 'AD FS certificates' 'Token-signing, token-decryption and service communication certificates' $d.AdfsCertificates @(@('Server', 'ComputerName'), @('Type', 'CertificateType'), @('Primary', { & $yn $_.IsPrimary }), @('Subject', 'Subject'), @('Thumbprint', 'Thumbprint'), @('Valid from', 'NotBefore'), @('Valid to', 'NotAfter')) @(16, 24, 9, 44, 44, 17, 17) 'Adfs'
        & $add 'Relying parties' 'Relying party trusts' $d.AdfsRelyingParties @(
            @('Server', 'ComputerName'), @('Name', 'Name'), @('Enabled', { & $yn $_.Enabled }), @('Access control policy', 'AccessControlPolicy'), @('Identifier', 'Identifier'), @('Issuance rules', { [int]$_.IssuanceTransformRules }),
            @('SAML endpoints', { [int]$_.SamlEndpoints }), @('WS-Fed endpoint', 'WsFedEndpoint'), @('Metadata URL', 'MetadataUrl'), @('Monitoring', { & $yn $_.MonitoringEnabled }), @('Auto update', { & $yn $_.AutoUpdateEnabled }), @('Encrypt claims', { & $yn $_.EncryptClaims }), @('Encryption certificate valid to', 'EncryptionCertificateNotAfter')) @(16, 34, 9, 24, 40, 12, 12, 34, 40, 11, 11, 12, 18) 'Adfs'
        & $add 'Claims providers' 'Claims provider trusts' $d.AdfsClaimsProviders @(@('Server', 'ComputerName'), @('Name', 'Name'), @('Enabled', { & $yn $_.Enabled }), @('Identifier', 'Identifier'), @('Metadata URL', 'MetadataUrl')) @(16, 30, 9, 40, 40) 'Adfs'
        & $add 'AD FS endpoints' 'Enabled endpoints' $d.AdfsEndpoints @(@('Server', 'ComputerName'), @('Endpoint', 'AddressPath'), @('Protocol', 'Protocol'), @('Through the proxy', { & $yn $_.Proxy }), @('Security mode', 'SecurityMode')) @(16, 46, 26, 14, 14) 'Adfs'
    }
    if ($d.HasWap) {
        & $add 'WAP servers' 'Web Application Proxy servers' $d.WapServers @(@('Server', 'ComputerName'), @('AD FS address', 'AdfsUrl'), @('Connected servers', 'ConnectedServers'), @('Configuration version', 'ConfigurationVersion'), @('Operating system', 'OperatingSystem')) @(16, 34, 40, 14, 34) 'Wap'
        & $add 'WAP applications' 'Published applications' $d.WapApplications @(
            @('Server', 'ComputerName'), @('Application', 'Name'), @('External URL', 'ExternalUrl'), @('Backend URL', 'BackendServerUrl'), @('Pre-authentication', 'PreAuthentication'), @('AD FS relying party', 'AdfsRelyingParty'),
            @('Backend SPN', 'BackendAuthenticationSpn'), @('HTTP redirect', { & $yn $_.HttpRedirect }), @('Certificate', 'CertificateSubject'), @('Thumbprint', 'CertificateThumbprint'), @('Valid to', 'CertificateNotAfter')) @(16, 28, 40, 40, 16, 28, 28, 12, 36, 44, 17) 'Wap'
    }
    if ($d.HasSharePoint) {
        & $add 'SharePoint farm' 'Build, configuration database and servers' $d.SPFarm @(@('Read from', 'ComputerName'), @('Build version', 'BuildVersion'), @('Configuration database', 'ConfigurationDatabase'), @('Database server', 'DatabaseServer'), @('Servers', 'Servers'), @('Farm id', 'FarmId')) @(16, 18, 30, 24, 50, 38) 'SharePoint'
        & $add 'SharePoint servers' 'Servers in the farm with MinRole' $d.SPServers @(@('Server', 'Server'), @('Role', 'Role'), @('Status', 'Status'), @('Compliant with MinRole', 'CompliantWithMinRole')) @(28, 22, 12, 20) 'SharePoint'
        & $add 'Web applications' 'Web applications with pool and authentication' $d.SPWebApplications @(@('Web application', 'WebApplication'), @('URL', 'Url'), @('Application pool', 'ApplicationPool'), @('Pool account', 'PoolAccount'), @('Claims based', { & $yn $_.ClaimsBased }), @('Central Administration', { & $yn $_.CentralAdmin }), @('Content databases', { [int]$_.ContentDatabases }), @('Max upload (MB)', { & $num $_.MaxUploadMB }), @('Recycle bin (days)', { & $num $_.RecycleBinDays })) @(30, 40, 26, 26, 12, 14, 12, 12, 12) 'SharePoint'
        & $add 'Alternate access mappings' 'Incoming and public URLs per zone' $d.SPAlternateUrls @(@('Incoming URL', 'IncomingUrl'), @('Zone', 'Zone'), @('Public URL', 'PublicUrl')) @(44, 12, 44) 'SharePoint'
        & $add 'Content databases' 'Content databases with server, sites and size' $d.SPContentDatabases @(@('Database', 'Database'), @('Server', 'Server'), @('Web application', 'WebApplication'), @('Sites', { [int]$_.Sites }), @('Max sites', { [int]$_.MaxSites }), @('Size (GB)', { & $num $_.SizeGB }), @('Status', 'Status')) @(34, 24, 30, 8, 10, 10, 10) 'SharePoint'
        & $add 'Site collections' 'Every site collection' $d.SPSites @(@('URL', 'Url'), @('Owner', 'Owner'), @('Content database', 'ContentDatabase'), @('Size (GB)', { & $num $_.SizeGB }), @('Last modified', 'LastModified'), @('Template', 'Template'), @('Read-only', { & $yn $_.ReadOnly })) @(50, 28, 30, 10, 17, 18, 10) 'SharePoint'
        & $add 'Service applications' 'Service applications' $d.SPServiceApplications @(@('Service application', 'ServiceApplication'), @('Type', 'Type'), @('Status', 'Status'), @('Application pool', 'ApplicationPool')) @(40, 40, 10, 30) 'SharePoint'
        & $add 'Services online' 'Services that are online, per server' $d.SPServiceInstances @(@('Service', 'Service'), @('Server', 'Server'), @('Status', 'Status')) @(50, 28, 10) 'SharePoint'
        & $add 'Farm solutions' 'Farm solutions and where they are deployed' $d.SPSolutions @(@('Solution', 'Solution'), @('Deployed', { & $yn $_.Deployed }), @('Deployed to', 'DeployedTo')) @(40, 10, 60) 'SharePoint'
        & $add 'Managed accounts' 'Managed accounts' $d.SPManagedAccounts @(@('Account', 'Account'), @('Automatic password change', { & $yn $_.AutomaticChange }), @('Password expires', 'PasswordExpiration')) @(34, 16, 17) 'SharePoint'
    }
    if ($d.HasDhcp) {
        & $add 'DHCP scopes' 'IPv4 and IPv6 scopes with range, exclusions, lease time, use and options' $d.DhcpScopes @(
            @('Server', 'ComputerName'), @('Family', 'Family'), @('Scope', 'Scope'), @('Name', 'Name'), @('Subnet mask', 'SubnetMask'), @('Start', 'StartRange'), @('End', 'EndRange'), @('Addresses', { & $num $_.Addresses }),
            @('Lease time', 'LeaseDuration'), @('State', 'State'), @('Free', { & $num $_.Free }), @('In use', { & $num $_.InUse }), @('Reserved', { & $num $_.Reserved }), @('Use %', { & $num $_.PercentInUse }),
            @('Exclusions', 'Exclusions'), @('Reservations', { & $num $_.ReservationCount }), @('Router', 'Router'), @('DNS servers', 'DnsServers'), @('Domain name', 'DomainName'), @('Dynamic DNS', 'DnsDynamicUpdates'),
            @('Failover', 'Failover'), @('Superscope', 'Superscope'), @('Description', 'Description')) @(16, 7, 18, 24, 15, 15, 15, 10, 14, 10, 9, 9, 9, 8, 30, 12, 26, 30, 22, 16, 20, 16, 30) 'Dhcp'
        & $add 'DHCP servers' 'Authorization, audit log, conflict detection, dynamic DNS update and server options' $d.DhcpServers @(
            @('Server', 'ComputerName'), @('Server name', 'ServerName'), @('Authorized in AD', { & $yn $_.AuthorizedInAD }), @('Version', 'Version'), @('Domain member', { & $yn $_.DomainJoined }), @('Conflict detection attempts', { & $num $_.ConflictDetectionAttempts }),
            @('Audit log', { & $yn $_.AuditLogEnabled }), @('Audit log folder', 'AuditLogPath'), @('Dynamic DNS updates', 'DnsDynamicUpdates'), @('Delete records at lease expiry', { & $yn $_.DnsDeleteOnLeaseExpiry }), @('Update for older clients', { & $yn $_.DnsUpdateOlderClients }),
            @('PTR update off', { & $yn $_.DnsDisablePtrUpdate }), @('Name protection', { & $yn $_.DnsNameProtection }), @('DNS registration account', 'DnsCredentialAccount'), @('Router (server)', 'ServerRouter'), @('DNS servers (server)', 'ServerDnsServers'), @('Domain name (server)', 'ServerDomainName'),
            @('IPv4 scopes', { & $num $_.ScopesIPv4 }), @('IPv6 scopes', { & $num $_.ScopesIPv6 }), @('Reservations', { & $num $_.Reservations }), @('Failover relationships', { & $num $_.FailoverRelationships }), @('Authorized servers in AD', 'AuthorizedServersInAD')) @(16, 28, 12, 9, 12, 12, 10, 34, 18, 14, 14, 12, 12, 26, 20, 28, 22, 10, 10, 12, 12, 50) 'Dhcp'
        & $add 'DHCP reservations' 'Reservations per scope' $d.DhcpReservations @(@('Server', 'ComputerName'), @('Family', 'Family'), @('Scope', 'Scope'), @('IP address', 'IPAddress'), @('Name', 'Name'), @('Client ID', 'ClientId'), @('Type', 'Type'), @('Description', 'Description')) @(16, 7, 18, 18, 30, 26, 10, 40) 'Dhcp'
        & $add 'DHCP exclusions' 'Exclusion ranges per scope' $d.DhcpExclusions @(@('Server', 'ComputerName'), @('Family', 'Family'), @('Scope', 'Scope'), @('From', 'StartRange'), @('To', 'EndRange')) @(16, 7, 18, 18, 18) 'Dhcp'
        & $add 'DHCP failover' 'Failover relationships' $d.DhcpFailover @(@('Server', 'ComputerName'), @('Relationship', 'Name'), @('Partner', 'PartnerServer'), @('Mode', 'Mode'), @('Role', 'ServerRole'), @('Load balance %', { & $num $_.LoadBalancePercent }), @('Reserve %', { & $num $_.ReservePercent }),
            @('Max client lead time', 'MaxClientLeadTime'), @('State switch interval', 'StateSwitchInterval'), @('State', 'State'), @('Automatic state transition', { & $yn $_.AutoStateTransition }), @('Message authentication', { & $yn $_.MessageAuthentication }), @('Scopes', 'Scopes')) @(16, 24, 24, 12, 10, 10, 10, 14, 14, 12, 12, 12, 40) 'Dhcp'
    }
    if ($d.HasDns) {
        & $add 'DNS zones' 'Zones with type, AD integration, replication scope, dynamic updates, DNSSEC and aging' $d.DnsZones @(
            @('Server', 'ComputerName'), @('Zone', 'Zone'), @('Type', 'ZoneType'), @('Lookup', 'Lookup'), @('AD-integrated', { & $yn $_.AdIntegrated }), @('Replication scope', 'ReplicationScope'), @('Directory partition', 'DirectoryPartition'),
            @('Dynamic updates', 'DynamicUpdate'), @('Signed (DNSSEC)', { & $yn $_.Signed }), @('Aging', { & $yn $_.AgingEnabled }), @('No-refresh interval', 'NoRefreshInterval'), @('Refresh interval', 'RefreshInterval'), @('Scavenging servers', 'ScavengeServers'),
            @('Master servers', 'MasterServers'), @('Zone file', 'ZoneFile'), @('Paused', { & $yn $_.Paused })) @(16, 34, 11, 9, 12, 14, 30, 18, 12, 8, 14, 14, 22, 24, 26, 8) 'Dns'
        & $add 'DNS servers' 'Recursion, forwarders, scavenging, DNSSEC and the global query block list' $d.DnsServers @(
            @('Server', 'ComputerName'), @('Server name', 'ServerName'), @('Version', 'Version'), @('Listening on', 'ListeningAddresses'), @('Recursion', { & $yn $_.RecursionEnabled }), @('Recursion timeout (s)', { & $num $_.RecursionTimeoutSeconds }), @('Secure responses', { & $yn $_.SecureResponses }),
            @('Forwarders', 'Forwarders'), @('Forwarder timeout (s)', { & $num $_.ForwarderTimeoutSeconds }), @('Root hints', { & $yn $_.UseRootHints }), @('Conditional forwarders', { & $num $_.ConditionalForwarders }), @('Scavenging', { & $yn $_.ScavengingEnabled }),
            @('Scavenging interval', 'ScavengingInterval'), @('No-refresh (default)', 'DefaultNoRefreshInterval'), @('Refresh (default)', 'DefaultRefreshInterval'), @('Last scavenging', 'LastScavenge'), @('DNSSEC validation', { & $yn $_.DnsSecValidation }),
            @('Signed zones', { & $num $_.SignedZones }), @('Block list', { & $yn $_.BlockListEnabled }), @('Block list names', 'BlockList'), @('Zones', { & $num $_.Zones })) @(16, 28, 12, 26, 10, 12, 12, 30, 12, 10, 12, 11, 14, 14, 14, 17, 12, 10, 10, 24, 8) 'Dns'
        & $add 'DNS forwarders' 'Server forwarders and conditional forwarders' $d.DnsForwarders @(@('Server', 'ComputerName'), @('Type', 'Type'), @('Zone', 'Zone'), @('Addresses', 'Addresses'), @('Timeout (s)', { & $num $_.TimeoutSeconds }), @('Root hints', { & $yn $_.UseRootHints }), @('AD-integrated', { & $yn $_.AdIntegrated }), @('Replication scope', 'ReplicationScope')) @(16, 12, 30, 40, 10, 10, 12, 16) 'Dns'
    }
    if ($d.HasIis) {
        & $add 'IIS servers' 'IIS version and counts per server' $d.IisServers @(@('Server', 'ComputerName'), @('IIS version', 'IisVersion'), @('Sites', { [int]$_.Sites }), @('Application pools', { [int]$_.ApplicationPools }), @('Applications', { [int]$_.Applications }), @('Default log folder', 'DefaultLogFolder')) @(16, 14, 9, 14, 12, 40) 'Iis'
        & $add 'IIS sites' 'Sites with state, pool, path and bindings' $d.IisSites @(@('Server', 'ComputerName'), @('Site', 'Site'), @('Id', { [int]$_.Id }), @('State', 'State'), @('Auto start', 'AutoStart'), @('Application pool', 'ApplicationPool'), @('Physical path', 'PhysicalPath'), @('Bindings', 'Bindings'), @('Log folder', 'LogFolder')) @(16, 24, 6, 10, 10, 20, 34, 46, 34) 'Iis'
        & $add 'IIS bindings' 'Bindings with the certificate on HTTPS' $d.IisBindings @(@('Server', 'ComputerName'), @('Site', 'Site'), @('Protocol', 'Protocol'), @('IP', 'IPAddress'), @('Port', 'Port'), @('Host name', 'HostName'), @('SSL flags', 'SslFlags'), @('Certificate', 'CertificateSubject'), @('Thumbprint', 'CertificateThumbprint'), @('Valid to', 'CertificateNotAfter')) @(16, 24, 10, 14, 8, 30, 9, 36, 44, 17) 'Iis'
        & $add 'IIS application pools' 'Application pools' $d.IisAppPools @(@('Server', 'ComputerName'), @('Pool', 'ApplicationPool'), @('.NET CLR', 'RuntimeVersion'), @('Pipeline', 'PipelineMode'), @('Identity', 'Identity'), @('User name', 'UserName'), @('Start mode', 'StartMode'), @('Auto start', 'AutoStart'), @('32-bit', 'Enable32Bit'), @('Idle timeout', 'IdleTimeout'), @('Recycle interval', 'RecycleInterval'), @('Sites', 'Sites')) @(16, 24, 10, 12, 22, 24, 12, 10, 8, 12, 14, 34) 'Iis'
        & $add 'IIS applications' 'Applications and virtual directories' $d.IisApplications @(@('Server', 'ComputerName'), @('Site', 'Site'), @('Application', 'Application'), @('Virtual directory', 'VirtualDirectory'), @('Physical path', 'PhysicalPath'), @('Pool', 'ApplicationPool')) @(16, 24, 20, 18, 44, 22) 'Iis'
    }

    $keep = @($specs | Where-Object { $partsOf[$Area] -contains $_.Part })
    $specs.Clear(); foreach ($k in $keep) { $specs.Add($k) }
    if (-not $specs.Count) { Write-Host "No $areaName data in $SourceFolder - no workbook built." -ForegroundColor Yellow; return }
    $outDir = Join-Path (Join-Path $SourceFolder 'Report') 'excelkpi'
    if (-not (Test-Path $outDir)) { New-Item -Path $outDir -ItemType Directory -Force | Out-Null }
    $out = Join-Path $outDir "$(Get-OnPremAreaName -Area $Area -Language $script:AdLang) KPI $(Get-Date -Format 'yyyy-MM-dd_HH.mm.ss').xlsx"
    $pkg = $null
    try {
        $pkg = Export-Excel -Path $out -WorksheetName 'Dashboard' -PassThru -InputObject @([pscustomobject]@{ x = '' })
        $ws = $pkg.Workbook.Worksheets['Dashboard']
        $ws.Cells.Clear()
        Add-AdXlTitle $ws $areaName "$($d.Environment) · collected $($d.Collected) · generated $(Get-Date -Format 'yyyy-MM-dd')" -BackSheet '' -Columns 8
        $kpis = @()
        if ($Area -eq 'AD') { $kpis += @{ L = 'Domains'; V = $d.ADDomains.Count; F = '#,##0' }, @{ L = 'Domain controllers'; V = $d.ADDomainControllers.Count; F = '#,##0' }, @{ L = 'Users'; V = $d.Users.Total; F = '#,##0' }, @{ L = 'Computers'; V = $d.ADComputers.Count; F = '#,##0' } }
        if ($Area -eq 'Servers') {
            if ($d.HasServer) { $kpis += @{ L = 'Windows servers'; V = $d.ServerInfo.Count; F = '#,##0' } }
            if ($d.HasDhcp) { $kpis += @{ L = 'DHCP scopes'; V = $d.DhcpScopes.Count; F = '#,##0' } }
            if ($d.HasDns) { $kpis += @{ L = 'DNS zones'; V = $d.Dns.Zones; F = '#,##0' } }
            if ($d.HasAdfs) { $kpis += @{ L = 'AD FS relying parties'; V = $d.RelyingPartyNames.Count; F = '#,##0' } }
            if ($d.HasIis) { $kpis += @{ L = 'IIS sites'; V = $d.IisSites.Count; F = '#,##0' } }
            if ($d.HasWap) { $kpis += @{ L = 'WAP applications'; V = @($d.WapApplications | Select-Object Name -Unique).Count; F = '#,##0' } }
        }
        if ($Area -eq 'SharePoint') { $kpis += @{ L = 'Servers in the farm'; V = $d.SPServers.Count; F = '#,##0' }, @{ L = 'Web applications'; V = $d.SPWebApplications.Count; F = '#,##0' }, @{ L = 'Site collections'; V = $d.SPSites.Count; F = '#,##0' }, @{ L = 'Content databases'; V = $d.SPContentDatabases.Count; F = '#,##0' } }
        Add-AdXlKpis $ws 5 1 @($kpis | Select-Object -First 4) -Span 2
        if ($kpis.Count -gt 4) { Add-AdXlKpis $ws 9 1 @($kpis | Select-Object -Skip 4 -First 4) -Span 2 }
        $listRow = if ($kpis.Count -gt 4) { 14 } else { 10 }
        Add-AdXlSection $ws "A$listRow" 'Sheets' 'Click a sheet name to open it'
        $parts = @{ AD = 'Active Directory'; Server = 'Windows servers'; Dhcp = 'DHCP'; Dns = 'DNS'; Adfs = 'AD FS'; Iis = 'IIS'; Wap = 'Web Application Proxy'; SharePoint = 'SharePoint Server' }
        $r = $listRow + 2
        $ws.Cells[$r, 1].Value = 'Sheet'; $ws.Cells[$r, 2].Value = 'Area'; $ws.Cells[$r, 3].Value = 'Rows'; $ws.Cells[$r, 4].Value = 'Content'
        Set-AdXlStyle $ws.Cells[$r, 1, $r, 4] -Bold -Color '#FFFFFF' -Fill '#0B2545'
        $i = 0
        foreach ($s in $specs) {
            $i++
            $nm = '{0:00} {1}' -f $i, $s.Title
            if ($nm.Length -gt 31) { $nm = $nm.Substring(0, 31) }   # Excel limit for sheet names
            $s | Add-Member -NotePropertyName Sheet -NotePropertyValue $nm -Force
            $r++
            Set-AdXlLink -Ws $ws -Address "A$r" -Sheet $s.Sheet -Text $s.Sheet
            $ws.Cells[$r, 2].Value = $parts[$s.Part]; $ws.Cells[$r, 3].Value = $s.Rows.Count; $ws.Cells[$r, 4].Value = $s.Sub
        }
        Set-AdXlWidths $ws @(34, 18, 9, 70, 16, 16, 16, 16)

        $n = 0
        foreach ($s in $specs) {
            $n++
            Write-Host "Progress: sheets $n of $($specs.Count) sheets ($($s.Sheet))"
            $w = $pkg.Workbook.Worksheets.Add($s.Sheet)
            Add-AdXlTitle $w $s.Sheet $s.Sub -Columns $s.Cols.Count
            $rows = foreach ($row in $s.Rows) {
                , @(foreach ($c in $s.Cols) { $v = if ($c[1] -is [scriptblock]) { $row | ForEach-Object $c[1] } else { $row.($c[1]) }; if ($null -eq $v) { '' } else { $v } })
            }
            $tname = 'tbl' + (($s.Title -replace '[^A-Za-z0-9]', ''))
            [void](Add-AdXlTable -Ws $w -Row 5 -Col 1 -Headers @($s.Cols | ForEach-Object { $_[0] }) -Data @($rows) -Name $tname)
            Set-AdXlWidths $w $s.Widths
            $w.View.FreezePanes(6, 2)
        }
        $pkg.Workbook.Worksheets['Dashboard'].Select()
        Close-ExcelPackage $pkg
        $pkg = $null
        Convert-AdXlsxLang -Path $out
    }
    catch {
        if ($pkg) { try { Close-ExcelPackage $pkg -NoSave } catch { Write-Host "  The workbook could not be closed: $($_.Exception.Message)" -ForegroundColor DarkGray } }
        throw "The on-premises workbook could not be built: $(Get-AutodocErrorDetail $_)"
    }
    Write-Host "  $areaName KPI workbook: $($specs.Count) sheets -> $out" -ForegroundColor DarkGreen
    $out
}
