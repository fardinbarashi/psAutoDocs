# Shared data layer for the on-premises documents (Excel, SVG, HTML, Word):
# reads the datasets of an on-premises export once, so every document shows the
# same numbers. Facts only.

function Test-OnPremExport {
    <# True when the export folder holds on-premises datasets (AD*, Server*, Adfs*, Iis*). #>
    param([string]$Folder)
    if (-not $Folder -or -not (Test-Path -LiteralPath $Folder)) { return $false }
    $raw = Join-Path $Folder 'rawDataJson'
    foreach ($n in 'ADForest', 'ADDomains', 'ServerInfo', 'DhcpServers', 'DnsServers', 'AdfsFarm', 'IisServers', 'WapServers', 'SPFarm') {
        if (Get-ChildItem -LiteralPath $raw -Filter "$n *.json" -ErrorAction SilentlyContinue | Select-Object -First 1) { return $true }
    }
    $false
}

function Get-OnPremReportData {
    <#
        Returns a hashtable with every on-premises dataset of the export (empty
        arrays when a dataset is missing), which parts are present, the name of
        the environment and the collection time.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFolder)

    $names = 'ADForest', 'ADDomains', 'ADDomainControllers', 'ADSites', 'ADSubnets', 'ADSiteLinks', 'ADTrusts', 'ADOUs', 'ADUsers', 'ADComputers', 'ADGroups',
    'ADPrivilegedMembers', 'ADPasswordPolicies', 'ADGPOs', 'ADServiceAccounts', 'ADDnsZones',
    'ServerInfo', 'ServerDisks', 'ServerNetwork', 'ServerRoles', 'ServerServices', 'ServerUpdates', 'ServerShares', 'ServerLocalAdmins', 'ServerSoftware',
    'DhcpServers', 'DhcpScopes', 'DhcpReservations', 'DhcpExclusions', 'DhcpFailover', 'DnsServers', 'DnsZones', 'DnsForwarders',
    'AdfsFarm', 'AdfsNodes', 'AdfsRelyingParties', 'AdfsClaimsProviders', 'AdfsCertificates', 'AdfsEndpoints',
    'IisServers', 'IisSites', 'IisBindings', 'IisApplications', 'IisAppPools', 'WapServers', 'WapApplications',
    'SPFarm', 'SPServers', 'SPWebApplications', 'SPAlternateUrls', 'SPContentDatabases', 'SPSites', 'SPServiceApplications', 'SPServiceInstances', 'SPSolutions', 'SPManagedAccounts'
    $d = @{}
    foreach ($n in $names) {
        $d[$n] = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName $n 6>$null | Where-Object { $null -ne $_ })
    }
    $forest = @($d.ADForest) | Select-Object -First 1
    $d.Forest = $forest
    $d.HasAD = [bool]($forest -or $d.ADDomains.Count)
    $d.HasServer = [bool]$d.ServerInfo.Count
    $d.HasDhcp = [bool]$d.DhcpServers.Count
    $d.HasDns = [bool]$d.DnsServers.Count
    $d.HasAdfs = [bool]$d.AdfsFarm.Count
    $d.HasIis = [bool]$d.IisServers.Count
    $d.HasWap = [bool]$d.WapServers.Count
    $d.HasSharePoint = [bool]$d.SPFarm.Count
    # the three document areas: Active Directory, Servers (Windows, DHCP, DNS, AD FS, IIS, WAP), SharePoint Server
    $d.Areas = @(); if ($d.HasAD) { $d.Areas += 'AD' }; if ($d.HasServer -or $d.HasDhcp -or $d.HasDns -or $d.HasAdfs -or $d.HasIis -or $d.HasWap) { $d.Areas += 'Servers' }; if ($d.HasSharePoint) { $d.Areas += 'SharePoint' }
    $d.Environment = if ($forest) { "$($forest.Name)" } elseif ($d.ServerInfo.Count) { "$(@($d.ServerInfo)[0].Domain)" } else { 'On-premises' }
    $leaf = Split-Path $SourceFolder -Leaf
    $d.Collected = if ($leaf -match '^(\d{4}-\d{2}-\d{2})_(\d{2})\.(\d{2})') { "$($Matches[1]) $($Matches[2]):$($Matches[3])" } else { $leaf }

    # user figures (enabled accounts, last logon in days)
    $now = Get-Date
    $enabled = @($d.ADUsers | Where-Object { "$($_.Enabled)" -eq 'True' })
    $u90 = 0; $uOld = 0; $uNever = 0
    foreach ($u in $enabled) {
        $age = $null
        if ("$($u.LastLogonDate)") { try { $age = ($now - [datetime]"$($u.LastLogonDate)").TotalDays } catch { $age = $null } }
        if ($null -eq $age) { $uNever++ } elseif ($age -le 90) { $u90++ } else { $uOld++ }
    }
    $d.Users = [pscustomobject]@{
        Total = $d.ADUsers.Count; Enabled = $enabled.Count; Disabled = $d.ADUsers.Count - $enabled.Count
        Logon90 = $u90; LogonOlder = $uOld; Never = $uNever
        PwdNeverExpires = @($enabled | Where-Object { "$($_.PasswordNeverExpires)" -eq 'True' }).Count
        WithSpn = @($d.ADUsers | Where-Object { "$($_.HasSPN)" -eq 'True' }).Count
        AdminCount = @($d.ADUsers | Where-Object { [int]"0$($_.AdminCount)" -eq 1 }).Count
    }
    $d.ComputersEnabled = @($d.ADComputers | Where-Object { "$($_.Enabled)" -eq 'True' }).Count
    # DHCP and DNS figures
    $v4 = @($d.DhcpScopes | Where-Object { "$($_.Family)" -eq 'IPv4' })
    $d.Dhcp = [pscustomobject]@{
        ScopesV4 = $v4.Count; ScopesV6 = @($d.DhcpScopes | Where-Object { "$($_.Family)" -eq 'IPv6' }).Count
        Active = @($d.DhcpScopes | Where-Object { "$($_.State)" -eq 'Active' }).Count
        Addresses = [double](($v4 | Measure-Object -Property Addresses -Sum).Sum); InUse = [double](($v4 | Measure-Object -Property InUse -Sum).Sum)
        Reservations = $d.DhcpReservations.Count; Failover = @($d.DhcpFailover | Select-Object Name -Unique).Count
        Authorized = @($d.DhcpServers | Where-Object { "$($_.AuthorizedInAD)" -eq 'True' }).Count
    }
    $d.Dns = [pscustomobject]@{
        Zones = @($d.DnsZones | Select-Object Zone -Unique).Count; AdIntegrated = @($d.DnsZones | Where-Object { "$($_.AdIntegrated)" -eq 'True' } | Select-Object Zone -Unique).Count
        Reverse = @($d.DnsZones | Where-Object { "$($_.Lookup)" -eq 'Reverse' } | Select-Object Zone -Unique).Count
        Conditional = @($d.DnsForwarders | Where-Object { "$($_.Type)" -eq 'Conditional' } | Select-Object Zone -Unique).Count
        Signed = @($d.DnsZones | Where-Object { "$($_.Signed)" -eq 'True' } | Select-Object Zone -Unique).Count
    }
    $d.RelyingPartyNames = @($d.AdfsRelyingParties | ForEach-Object { "$($_.Name)" } | Select-Object -Unique)
    $d
}

function Get-OnPremAreaName {
    <# Display name of a document area: AD, Servers, SharePoint. #>
    param([string]$Area, [string]$Language = 'en')
    switch ($Area) {
        'AD' { 'Active Directory' }
        'Servers' { if ($Language -eq 'sv') { 'Servrar' } else { 'Servers' } }
        'SharePoint' { 'SharePoint Server' }
        default { $Area }
    }
}

function Format-OnPremYesNo {
    <# Yes / No for a boolean-like value; other values are returned as text. #>
    param($Value)
    if ($Value -eq $true -or "$Value" -eq 'True') { 'Yes' } elseif ($Value -eq $false -or "$Value" -eq 'False') { 'No' } else { "$Value" }
}

function Get-OnPremCustomerName {
    <#
        Customer name for the on-premises Word documents, without typing it in:
        1) the tenant name from an Entra ID export on this computer whose
           domains match the AD domains or UPN suffixes (same organisation),
        2) otherwise the AD forest name (or the servers' domain).
        Returns '' when nothing is known.
    #>
    param($Forest, $AdDomains, $Users, $Servers, [string]$EntraRoot)

    $names = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    if ($Forest) {
        foreach ($v in @("$($Forest.Name)", "$($Forest.RootDomain)") + @("$($Forest.UPNSuffixes)" -split '[;,]')) { if ($v.Trim()) { [void]$names.Add($v.Trim()) } }
    }
    foreach ($d in @($AdDomains)) { foreach ($v in @("$($d.DNSRoot)", "$($d.Name)", "$($d.Domain)")) { if ($v.Trim()) { [void]$names.Add($v.Trim()) } } }
    foreach ($u in @($Users | Select-Object -First 5000)) { $upn = "$($u.UserPrincipalName)"; $i = $upn.IndexOf('@'); if ($i -gt 0) { [void]$names.Add($upn.Substring($i + 1)) } }

    if ($EntraRoot -and $names.Count) {
        $exports = Join-Path $EntraRoot 'files\exports'
        if (Test-Path $exports) {
            foreach ($dir in @(Get-ChildItem -Path $exports -Directory -ErrorAction SilentlyContinue | Sort-Object Name -Descending | Select-Object -First 10)) {
                try {
                    $t = @(Get-AutodocExportData -ExportFolder $dir.FullName -BaseName 'TenantInformation' 6>$null) | Select-Object -First 1
                    if (-not $t -or -not "$($t.TenantName)".Trim()) { continue }
                    $doms = @(Get-AutodocExportData -ExportFolder $dir.FullName -BaseName 'TenantInformationDomain' 6>$null | ForEach-Object { "$($_.Domain)" }) + @("$($t.PrimaryDomain)")
                    foreach ($dm in $doms) { if ($dm -and $names.Contains($dm.Trim())) { return "$($t.TenantName)".Trim() } }
                }
                catch { continue }
            }
        }
    }
    if ($Forest -and "$($Forest.Name)".Trim()) { return "$($Forest.Name)".Trim() }
    $s = @($Servers | Where-Object { "$($_.Domain)".Trim() } | Select-Object -First 1)
    if ($s) { return "$($s[0].Domain)".Trim() }
    return ''
}
