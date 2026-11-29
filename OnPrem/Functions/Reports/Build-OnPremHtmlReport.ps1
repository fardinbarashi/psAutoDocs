function Build-OnPremHtmlReport {
    <#
        HTML report of one on-premises area: one self-contained page with the
        maps of the area (tab Maps) and filterable, sortable tables (tab
        Tables), with the same look as the Entra ID report. Reads the latest
        "<area> - *" maps from <export>\Report\svg and writes
        <export>\Report\html\<area> - Full report <stamp>.html.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFolder, [ValidateSet('AD', 'Servers', 'SharePoint')][string]$Area = 'AD')

    $d = Get-OnPremReportData -SourceFolder $SourceFolder
    $areaName = Get-OnPremAreaName -Area $Area
    if ($d.Areas -notcontains $Area) { Write-Host "No $areaName data in $SourceFolder - no HTML report built." -ForegroundColor Yellow; return }
    $svgDir = Join-Path (Join-Path $SourceFolder 'Report') 'svg'
    $stampRx = ' \d{4}-\d{2}-\d{2}_\d{2}\.\d{2}\.\d{2}$'
    $order = if ($Area -eq 'SharePoint') { @('Farm', 'Sites') } else { @('Overview', 'Sites', 'Users and computers', 'Windows servers', 'DHCP', 'DNS', 'AD FS', 'IIS', 'Web Application Proxy') }
    $prefix = "$areaName - "
    $maps = @(Get-ChildItem -Path $svgDir -Filter "$prefix*.svg" -ErrorAction SilentlyContinue |
            Group-Object { $_.BaseName -replace $stampRx, '' } |
            ForEach-Object { $_.Group | Sort-Object LastWriteTime | Select-Object -Last 1 } |
            Sort-Object @{ E = { $t = ($_.BaseName -replace $stampRx, '').Substring($prefix.Length); $i = [array]::IndexOf($order, $t); if ($i -lt 0) { 99 } else { $i } } })
    function HtmlEnc([string]$s) { [System.Net.WebUtility]::HtmlEncode("$s") }
    $today = Get-Date -Format 'yyyy-MM-dd'
    $yn = { param($v) Format-OnPremYesNo $v }

    function New-HtmlTableInner($id, $title, $cols, $rows) {
        $t = [System.Text.StringBuilder]::new()
        $n = @($rows).Count
        [void]$t.Append("  <div class='tbltools'><input id='$id-q' oninput=""tblFilter('$id')"" placeholder='Filter $n rows...'><span class='count'><b id='$id-count'>$n</b> of $n</span>")
        [void]$t.Append("<div class='colpick'><button type='button' onclick=""colMenu('$id')"">Columns &#9662;</button><div class='colmenu' id='$id-cols'>")
        for ($ci = 0; $ci -lt $cols.Count; $ci++) { [void]$t.Append("<label><input type='checkbox' checked onchange=""colToggle('$id-t',$ci,this.checked)""> $([System.Net.WebUtility]::HtmlEncode($cols[$ci].H))</label>") }
        [void]$t.AppendLine('</div></div></div>')
        [void]$t.AppendLine("  <div class='tblwrap'><table class='data' id='$id-t'><thead><tr>")
        for ($ci = 0; $ci -lt $cols.Count; $ci++) { [void]$t.Append("<th onclick=""tblSort('$id-t',$ci,this)"">$([System.Net.WebUtility]::HtmlEncode($cols[$ci].H))</th>") }
        [void]$t.AppendLine('</tr></thead><tbody>')
        foreach ($r in $rows) {
            [void]$t.Append('<tr>')
            foreach ($col in $cols) {
                $val = $r.($col.K)
                if ($col.Num) { [void]$t.Append("<td data-v='$([double]$val)' style='text-align:right'>$('{0:N0}' -f [double]$val)</td>") }
                else { [void]$t.Append("<td>$([System.Net.WebUtility]::HtmlEncode("$val"))</td>") }
            }
            [void]$t.Append('</tr>')
        }
        [void]$t.AppendLine('</tbody></table></div>')
        return $t.ToString()
    }

    $tables = [System.Collections.Generic.List[object]]::new()
    $addTable = {
        param($id, $title, $cols, $rows)
        $rows = @($rows)
        if ($rows.Count) { $tables.Add(@{ Id = $id; Title = $title; Inner = (New-HtmlTableInner $id $title $cols $rows) }) }
    }
    if ($Area -eq 'AD') {
        & $addTable 'tbl-dom' 'Domains' @(@{H='Domain';K='Domain'}, @{H='NetBIOS name';K='NetBIOSName'}, @{H='Domain mode';K='DomainMode'}, @{H='Parent domain';K='ParentDomain'}, @{H='Child domains';K='ChildDomains'}, @{H='PDC emulator';K='PDCEmulator'}, @{H='RID master';K='RIDMaster'}, @{H='Infrastructure master';K='InfrastructureMaster'}) $d.ADDomains
        & $addTable 'tbl-dc' 'Domain controllers' @(@{H='Name';K='HostName'}, @{H='Domain';K='Domain'}, @{H='Site';K='Site'}, @{H='IP address';K='IPv4Address'}, @{H='Operating system';K='OperatingSystem'}, @{H='FSMO roles';K='OperationMasterRoles'}) $d.ADDomainControllers
        & $addTable 'tbl-site' 'Sites' @(@{H='Site';K='Name'}, @{H='Subnets';K='Subnets'}, @{H='Domain controllers';K='DomainControllers'}, @{H='Location';K='Location'}, @{H='Description';K='Description'}) $d.ADSites
        & $addTable 'tbl-subnet' 'Subnets per site' @(@{H='Subnet';K='Name'}, @{H='Site';K='Site'}, @{H='Location';K='Location'}, @{H='Description';K='Description'}) @($d.ADSubnets | Sort-Object Site, Name)
        & $addTable 'tbl-link' 'Site links' @(@{H='Site link';K='Name'}, @{H='Replication cost';K='Cost';Num=$true}, @{H='Replication interval (min)';K='ReplicationInterval';Num=$true}, @{H='Sites';K='Sites'}, @{H='Description';K='Description'}) $d.ADSiteLinks
        & $addTable 'tbl-usr' 'Users' @(@{H='Account';K='SamAccountName'}, @{H='Display name';K='DisplayName'}, @{H='Domain';K='Domain'}, @{H='Enabled';K='EnabledText'}, @{H='Last logon';K='LastLogonDate'}, @{H='Password last set';K='PasswordLastSet'}, @{H='Department';K='Department'}) @($d.ADUsers | ForEach-Object { $_ | Select-Object *, @{ N = 'EnabledText'; E = { & $yn $_.Enabled } } })
        & $addTable 'tbl-cmp' 'Computers' @(@{H='Name';K='Name'}, @{H='Domain';K='Domain'}, @{H='Operating system';K='OperatingSystem'}, @{H='Enabled';K='EnabledText'}, @{H='Last logon';K='LastLogonDate'}) @($d.ADComputers | ForEach-Object { $_ | Select-Object *, @{ N = 'EnabledText'; E = { & $yn $_.Enabled } } })
        & $addTable 'tbl-grp' 'Groups' @(@{H='Group';K='Name'}, @{H='Domain';K='Domain'}, @{H='Scope';K='GroupScope'}, @{H='Type';K='GroupCategory'}, @{H='Direct members';K='MemberCount';Num=$true}, @{H='Description';K='Description'}) $d.ADGroups
        & $addTable 'tbl-priv' 'Privileged groups' @(@{H='Group';K='Group'}, @{H='Domain';K='Domain'}, @{H='Member';K='Member'}, @{H='Member type';K='MemberType'}) @($d.ADPrivilegedMembers | Where-Object { "$($_.Member)" })
        & $addTable 'tbl-gpo' 'Group Policy' @(@{H='GPO';K='Name'}, @{H='Domain';K='Domain'}, @{H='Status';K='Status'}, @{H='Links';K='LinkCount';Num=$true}, @{H='Linked to';K='LinkedTo'}, @{H='Modified';K='Modified'}) $d.ADGPOs
        & $addTable 'tbl-ou' 'Organizational units' @(@{H='OU';K='CanonicalName'}, @{H='Linked GPOs';K='LinkedGPOs';Num=$true}, @{H='Description';K='Description'}) $d.ADOUs
    }
    if ($Area -eq 'Servers') {
        & $addTable 'tbl-srv' 'Windows servers' @(@{H='Server';K='ComputerName'}, @{H='Operating system';K='OperatingSystem'}, @{H='Role';K='DomainRole'}, @{H='Logical processors';K='LogicalProcessors';Num=$true}, @{H='Memory (GB)';K='MemoryGB';Num=$true}, @{H='Last boot';K='LastBootUpTime'}) $d.ServerInfo
        & $addTable 'tbl-svc' 'Services' @(@{H='Server';K='ComputerName'}, @{H='Service';K='DisplayName'}, @{H='Start mode';K='StartMode'}, @{H='State';K='State'}, @{H='Account';K='Account'}) $d.ServerServices
        & $addTable 'tbl-sw' 'Installed programs' @(@{H='Server';K='ComputerName'}, @{H='Program';K='Name'}, @{H='Version';K='Version'}, @{H='Publisher';K='Publisher'}) $d.ServerSoftware
    }
    if ($Area -eq 'Servers') {
        & $addTable 'tbl-dhcpsrv' 'DHCP servers' @(@{H='Server';K='ServerName'}, @{H='Authorized in AD';K='AuthText'}, @{H='Version';K='Version'}, @{H='Conflict detection';K='ConflictDetectionAttempts'}, @{H='Audit log';K='AuditText'}, @{H='Dynamic DNS';K='DnsDynamicUpdates'}, @{H='DNS registration account';K='DnsCredentialAccount'}) @($d.DhcpServers | ForEach-Object { $_ | Select-Object *, @{ N = 'AuthText'; E = { & $yn $_.AuthorizedInAD } }, @{ N = 'AuditText'; E = { & $yn $_.AuditLogEnabled } } })
        & $addTable 'tbl-dhcpscope' 'DHCP scopes' @(@{H='Server';K='ComputerName'}, @{H='Scope';K='Scope'}, @{H='Name';K='Name'}, @{H='Start';K='StartRange'}, @{H='End';K='EndRange'}, @{H='Exclusions';K='Exclusions'}, @{H='Lease time';K='LeaseDuration'}, @{H='State';K='State'}, @{H='Free';K='Free';Num=$true}, @{H='In use';K='InUse';Num=$true}, @{H='Use %';K='PercentInUse'}, @{H='Router';K='Router'}, @{H='DNS servers';K='DnsServers'}, @{H='Domain name';K='DomainName'}, @{H='Failover';K='Failover'}) @($d.DhcpScopes | Sort-Object ComputerName, Family, Scope)
        & $addTable 'tbl-dhcpres' 'DHCP reservations' @(@{H='Server';K='ComputerName'}, @{H='Scope';K='Scope'}, @{H='IP address';K='IPAddress'}, @{H='Name';K='Name'}, @{H='Client ID';K='ClientId'}, @{H='Description';K='Description'}) $d.DhcpReservations
        & $addTable 'tbl-dhcpfo' 'DHCP failover' @(@{H='Server';K='ComputerName'}, @{H='Relationship';K='Name'}, @{H='Partner';K='PartnerServer'}, @{H='Mode';K='Mode'}, @{H='Role';K='ServerRole'}, @{H='State';K='State'}, @{H='Scopes';K='Scopes'}) $d.DhcpFailover
        & $addTable 'tbl-dnszone' 'DNS zones' @(@{H='Server';K='ComputerName'}, @{H='Zone';K='Zone'}, @{H='Type';K='ZoneType'}, @{H='Lookup';K='Lookup'}, @{H='AD-integrated';K='AdText'}, @{H='Replication scope';K='ReplicationScope'}, @{H='Dynamic updates';K='DynamicUpdate'}, @{H='Signed';K='SignedText'}, @{H='Aging';K='AgingText'}, @{H='No-refresh';K='NoRefreshInterval'}, @{H='Refresh';K='RefreshInterval'}) @($d.DnsZones | ForEach-Object { $_ | Select-Object *, @{ N = 'AdText'; E = { & $yn $_.AdIntegrated } }, @{ N = 'SignedText'; E = { & $yn $_.Signed } }, @{ N = 'AgingText'; E = { & $yn $_.AgingEnabled } } })
        & $addTable 'tbl-dnsfwd' 'DNS forwarders' @(@{H='Server';K='ComputerName'}, @{H='Type';K='Type'}, @{H='Zone';K='Zone'}, @{H='Addresses';K='Addresses'}, @{H='Timeout (s)';K='TimeoutSeconds'}, @{H='Replication scope';K='ReplicationScope'}) $d.DnsForwarders
        & $addTable 'tbl-dnssrv' 'DNS servers' @(@{H='Server';K='ServerName'}, @{H='Version';K='Version'}, @{H='Recursion';K='RecText'}, @{H='Forwarders';K='Forwarders'}, @{H='Scavenging';K='ScvText'}, @{H='Scavenging interval';K='ScavengingInterval'}, @{H='DNSSEC validation';K='SecText'}, @{H='Block list';K='BlockList'}) @($d.DnsServers | ForEach-Object { $_ | Select-Object *, @{ N = 'RecText'; E = { & $yn $_.RecursionEnabled } }, @{ N = 'ScvText'; E = { & $yn $_.ScavengingEnabled } }, @{ N = 'SecText'; E = { & $yn $_.DnsSecValidation } } })
        & $addTable 'tbl-rp' 'AD FS relying parties' @(@{H='Server';K='ComputerName'}, @{H='Name';K='Name'}, @{H='Enabled';K='EnabledText'}, @{H='Access control policy';K='AccessControlPolicy'}, @{H='Identifier';K='Identifier'}) @($d.AdfsRelyingParties | ForEach-Object { $_ | Select-Object *, @{ N = 'EnabledText'; E = { & $yn $_.Enabled } } })
        & $addTable 'tbl-adfscert' 'AD FS certificates' @(@{H='Server';K='ComputerName'}, @{H='Type';K='CertificateType'}, @{H='Subject';K='Subject'}, @{H='Valid from';K='NotBefore'}, @{H='Valid to';K='NotAfter'}) $d.AdfsCertificates
    }
    if ($Area -eq 'Servers') {
        & $addTable 'tbl-wap' 'WAP applications' @(@{H='Server';K='ComputerName'}, @{H='Application';K='Name'}, @{H='External URL';K='ExternalUrl'}, @{H='Backend URL';K='BackendServerUrl'}, @{H='Pre-authentication';K='PreAuthentication'}, @{H='Certificate valid to';K='CertificateNotAfter'}) $d.WapApplications
    }
    if ($Area -eq 'SharePoint') {
        & $addTable 'tbl-spsrv' 'Servers in the farm' @(@{H='Server';K='Server'}, @{H='Role';K='Role'}, @{H='Status';K='Status'}, @{H='Compliant with MinRole';K='MinRoleText'}) @($d.SPServers | ForEach-Object { $_ | Select-Object *, @{ N = 'MinRoleText'; E = { & $yn $_.CompliantWithMinRole } } })
        & $addTable 'tbl-spweb' 'Web applications' @(@{H='Web application';K='WebApplication'}, @{H='URL';K='Url'}, @{H='Application pool';K='ApplicationPool'}, @{H='Content databases';K='ContentDatabases';Num=$true}) $d.SPWebApplications
        & $addTable 'tbl-spdb' 'Content databases' @(@{H='Database';K='Database'}, @{H='Server';K='Server'}, @{H='Web application';K='WebApplication'}, @{H='Sites';K='Sites';Num=$true}, @{H='Size (GB)';K='SizeGB'}) $d.SPContentDatabases
        & $addTable 'tbl-spsite' 'Site collections' @(@{H='URL';K='Url'}, @{H='Owner';K='Owner'}, @{H='Database';K='ContentDatabase'}, @{H='Size (GB)';K='SizeGB'}, @{H='Last modified';K='LastModified'}) $d.SPSites
        & $addTable 'tbl-spsa' 'Service applications' @(@{H='Service application';K='ServiceApplication'}, @{H='Type';K='Type'}, @{H='Status';K='Status'}) $d.SPServiceApplications
        & $addTable 'tbl-spsol' 'Farm solutions' @(@{H='Solution';K='Solution'}, @{H='Deployed';K='Deployed'}, @{H='Deployed to';K='DeployedTo'}) $d.SPSolutions
    }
    if ($Area -eq 'Servers') {
        & $addTable 'tbl-iis' 'IIS sites' @(@{H='Server';K='ComputerName'}, @{H='Site';K='Site'}, @{H='State';K='State'}, @{H='Application pool';K='ApplicationPool'}, @{H='Physical path';K='PhysicalPath'}, @{H='Bindings';K='Bindings'}) $d.IisSites
        & $addTable 'tbl-bind' 'IIS bindings' @(@{H='Server';K='ComputerName'}, @{H='Site';K='Site'}, @{H='Protocol';K='Protocol'}, @{H='Port';K='Port'}, @{H='Host name';K='HostName'}, @{H='Certificate';K='CertificateSubject'}, @{H='Valid to';K='CertificateNotAfter'}) $d.IisBindings
        & $addTable 'tbl-pool' 'IIS application pools' @(@{H='Server';K='ComputerName'}, @{H='Pool';K='ApplicationPool'}, @{H='.NET CLR';K='RuntimeVersion'}, @{H='Pipeline';K='PipelineMode'}, @{H='Identity';K='Identity'}, @{H='Sites';K='Sites'}) $d.IisAppPools
    }
    $tableSections = @($tables)

    $cards = @()
    if ($Area -eq 'AD') { $cards += @{ L = 'Domains'; V = $d.ADDomains.Count; T = 'tbl-dom' }, @{ L = 'Domain controllers'; V = $d.ADDomainControllers.Count; T = 'tbl-dc' }, @{ L = 'Users'; V = $d.Users.Total; T = 'tbl-usr' }, @{ L = 'Computers'; V = $d.ADComputers.Count; T = 'tbl-cmp' } }
    if ($Area -eq 'Servers') {
        if ($d.HasServer) { $cards += @{ L = 'Windows servers'; V = $d.ServerInfo.Count; T = 'tbl-srv' } }
        if ($d.HasDhcp) { $cards += @{ L = 'DHCP scopes'; V = $d.DhcpScopes.Count; T = 'tbl-dhcpscope' } }
        if ($d.HasDns) { $cards += @{ L = 'DNS zones'; V = $d.Dns.Zones; T = 'tbl-dnszone' } }
        if ($d.HasAdfs) { $cards += @{ L = 'Relying parties'; V = $d.RelyingPartyNames.Count; T = 'tbl-rp' } }
        if ($d.HasIis) { $cards += @{ L = 'IIS sites'; V = $d.IisSites.Count; T = 'tbl-iis' } }
        if ($d.HasWap) { $cards += @{ L = 'WAP applications'; V = @($d.WapApplications | Select-Object Name -Unique).Count; T = 'tbl-wap' } }
    }
    if ($Area -eq 'SharePoint') { $cards += @{ L = 'Servers'; V = $d.SPServers.Count; T = 'tbl-spsrv' }, @{ L = 'Web applications'; V = $d.SPWebApplications.Count; T = 'tbl-spweb' }, @{ L = 'Site collections'; V = $d.SPSites.Count; T = 'tbl-spsite' }, @{ L = 'Content databases'; V = $d.SPContentDatabases.Count; T = 'tbl-spdb' } }

    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine('<!doctype html><html lang="en"><head><meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$sb.AppendLine("<title>$(HtmlEnc $d.Environment) - $(HtmlEnc $areaName) documentation</title>")
    [void]$sb.AppendLine(@'
<style>
  :root { --blue:#0F6CBD; --blue-d:#0B4C87; --ink:#1a1a1a; --muted:#5b6470; --line:#e3e6ea; --bg:#f4f6f8; }
  * { box-sizing:border-box; }
  body { margin:0; font-family:'Segoe UI',system-ui,sans-serif; color:var(--ink); background:var(--bg); }
  header.top { background:linear-gradient(135deg,var(--blue),var(--blue-d)); color:#fff; padding:28px 32px; }
  header.top h1 { margin:0 0 4px; font-size:24px; }
  header.top .sub { opacity:.92; font-size:14px; line-height:1.5; }
  .summary { display:flex; flex-wrap:wrap; gap:12px; margin-top:16px; }
  .summary .card { background:rgba(255,255,255,.15); border:1px solid rgba(255,255,255,.25); border-radius:8px; padding:10px 16px; min-width:120px; }
  .summary .card .v { font-size:20px; font-weight:700; }
  .summary .card .l { font-size:12px; opacity:.9; }
  .summary a.card { color:#fff; text-decoration:none; cursor:pointer; transition:background .15s; }
  .summary a.card:hover, .summary a.card:focus { background:rgba(255,255,255,.28); border-color:rgba(255,255,255,.6); outline:none; }
  .wrap { max-width:1680px; margin:0 auto; padding:24px 32px 24px; display:flex; gap:28px; align-items:flex-start; }
  nav.toc { flex:0 0 250px; width:250px; background:#fff; border:1px solid var(--line); border-radius:10px; padding:16px 18px; position:sticky; top:16px; max-height:calc(100vh - 32px); overflow:auto; }
  nav.toc h2 { margin:0 0 10px; font-size:13px; color:var(--muted); text-transform:uppercase; letter-spacing:.04em; }
  nav.toc ul { margin:0; padding:0; list-style:none; display:flex; flex-direction:column; gap:2px; }
  nav.toc a { display:block; color:var(--blue); text-decoration:none; font-size:14px; padding:6px 8px; border-radius:6px; }
  nav.toc a:hover { background:var(--bg); }
  .content { flex:1; min-width:0; }
  .tabs { display:flex; gap:4px; margin-bottom:20px; border-bottom:2px solid var(--line); }
  .tabs .tab { padding:10px 22px; border:none; background:none; font-size:15px; font-weight:600; color:var(--muted); cursor:pointer; border-bottom:3px solid transparent; margin-bottom:-2px; }
  .tabs .tab:hover { color:var(--blue); }
  .tabs .tab.active { color:var(--blue); border-bottom-color:var(--blue); }
  section.map { background:#fff; border:1px solid var(--line); border-radius:10px; margin-bottom:22px; overflow:hidden; scroll-margin-top:16px; }
  section.map > h2 { margin:0; padding:14px 20px; font-size:17px; border-bottom:1px solid var(--line); }
  section.map .canvas { max-height:85vh; overflow:auto; padding:16px 20px; background:#fff; }
  section.map .canvas svg { display:block; height:auto; max-width:100%; }
  footer { text-align:center; color:var(--muted); font-size:12px; padding:24px; }
  section.tbl { background:#fff; border:1px solid var(--line); border-radius:10px; margin-bottom:22px; overflow:hidden; scroll-margin-top:16px; }
  section.tbl > h2 { margin:0; padding:14px 20px; font-size:17px; border-bottom:1px solid var(--line); }
  .tbltools { display:flex; align-items:center; gap:12px; padding:12px 20px; border-bottom:1px solid var(--line); background:#fafbfc; }
  .tbltools input { flex:1; max-width:340px; padding:8px 12px; border:1px solid var(--line); border-radius:6px; font-size:14px; }
  .tbltools .count { color:var(--muted); font-size:13px; }
  .colpick { position:relative; }
  .colpick > button { padding:8px 12px; border:1px solid var(--line); border-radius:6px; background:#fff; cursor:pointer; font-size:13px; }
  .colpick > button:hover { background:var(--bg); }
  .colmenu { display:none; position:absolute; right:0; top:38px; background:#fff; border:1px solid var(--line); border-radius:8px; box-shadow:0 6px 20px rgba(0,0,0,.14); padding:8px; z-index:20; min-width:190px; max-height:320px; overflow:auto; }
  .colmenu label { display:block; padding:5px 8px; font-size:13px; white-space:nowrap; cursor:pointer; }
  .colmenu label:hover { background:var(--bg); border-radius:4px; }
  .colmenu input { margin-right:8px; }
  .tblwrap { max-height:70vh; overflow:auto; }
  table.data { border-collapse:collapse; width:100%; font-size:13px; }
  table.data thead th { position:sticky; top:0; background:#eef3f8; text-align:left; padding:9px 14px; border-bottom:2px solid var(--line); cursor:pointer; white-space:nowrap; user-select:none; }
  table.data thead th:hover { background:#e2ebf5; }
  table.data thead th::after { content:''; }
  table.data thead th[data-dir=asc]::after  { content:' \25B2'; font-size:10px; }
  table.data thead th[data-dir=desc]::after { content:' \25BC'; font-size:10px; }
  table.data td { padding:7px 14px; border-bottom:1px solid #eef1f4; white-space:normal; word-break:break-word; overflow-wrap:anywhere; vertical-align:top; max-width:340px; }
  table.data td[data-v] { white-space:nowrap; max-width:none; }
  table.data tbody tr:nth-child(even) { background:#fafbfc; }
  table.data tbody tr:hover { background:#eef6ff; }
</style></head><body>
'@)
    [void]$sb.AppendLine('<header class="top">')
    [void]$sb.AppendLine("  <h1>$(HtmlEnc $d.Environment)</h1>")
    [void]$sb.AppendLine("  <div class='sub'>$(HtmlEnc "$areaName  |  Collected $($d.Collected)  |  Generated $today")</div>")
    if ($cards.Count) {
        [void]$sb.AppendLine('  <div class="summary">')
        # a card opens the Tables tab at the table with the same rows; a card without a table stays plain
        $tableIds = @($tableSections | ForEach-Object { $_.Id })
        foreach ($c in $cards) {
            $inner = "<div class='v'>$('{0:N0}' -f [int]$c.V)</div><div class='l'>$(HtmlEnc $c.L)</div>"
            if ($c.T -and $tableIds -contains $c.T) { [void]$sb.AppendLine("    <a class='card' href='#$($c.T)' title='Show the table' onclick=""showTab('tables')"">$inner</a>") }
            else { [void]$sb.AppendLine("    <div class='card'>$inner</div>") }
        }
        [void]$sb.AppendLine('  </div>')
    }
    [void]$sb.AppendLine('</header>')
    [void]$sb.AppendLine('<div class="wrap">')
    $idx = 0
    $sections = @(foreach ($mp in $maps) { [pscustomobject]@{ Id = 'map' + (++$idx); Title = ($mp.BaseName -replace $stampRx, '').Substring($prefix.Length); File = $mp.FullName } })
    [void]$sb.AppendLine('<nav class="toc">')
    if ($sections.Count) {
        [void]$sb.AppendLine('  <h2>Maps</h2><ul>')
        foreach ($s in $sections) { [void]$sb.AppendLine("    <li><a href='#$($s.Id)' onclick=""showTab('maps')"">$(HtmlEnc $s.Title)</a></li>") }
        [void]$sb.AppendLine('  </ul>')
    }
    if ($tableSections.Count) {
        [void]$sb.AppendLine('  <h2 style="margin-top:16px">Tables</h2><ul>')
        foreach ($ts in $tableSections) { [void]$sb.AppendLine("    <li><a href='#$($ts.Id)' onclick=""showTab('tables')"">$(HtmlEnc $ts.Title)</a></li>") }
        [void]$sb.AppendLine('  </ul>')
    }
    [void]$sb.AppendLine('</nav>')
    [void]$sb.AppendLine('<div class="content">')
    [void]$sb.AppendLine('  <div class="tabs">')
    [void]$sb.AppendLine("    <button class='tab active' data-tab='maps' onclick=""showTab('maps')"">Maps</button>")
    if ($tableSections.Count) { [void]$sb.AppendLine("    <button class='tab' data-tab='tables' onclick=""showTab('tables')"">Tables</button>") }
    [void]$sb.AppendLine('  </div>')
    [void]$sb.AppendLine('<div id="panel-maps">')
    if (-not $sections.Count) { [void]$sb.AppendLine("<p>No maps were found in $(HtmlEnc $svgDir).</p>") }
    foreach ($s in $sections) {
        $svg = ConvertTo-AdHtmlMapSvg ((Get-Content -Raw -LiteralPath $s.File) -replace '(?s)^\s*<\?xml.*?\?>', '')
        [void]$sb.AppendLine("<section class='map' id='$($s.Id)'>")
        [void]$sb.AppendLine("  <h2>$(HtmlEnc $s.Title)</h2>")
        [void]$sb.AppendLine("  <div class='canvas'>$svg</div>")
        [void]$sb.AppendLine('</section>')
    }
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('<div id="panel-tables" style="display:none">')
    foreach ($ts in $tableSections) { [void]$sb.AppendLine("<section class='tbl' id='$($ts.Id)'><h2>$(HtmlEnc $ts.Title)</h2>$($ts.Inner)</section>") }
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine("<footer>$(HtmlEnc $d.Environment) - $(HtmlEnc $areaName) - $today</footer>")
    [void]$sb.AppendLine(@'
<script>
function showTab(name){
  var pm=document.getElementById('panel-maps'), pt=document.getElementById('panel-tables');
  if(pm) pm.style.display=(name==='maps')?'':'none';
  if(pt) pt.style.display=(name==='tables')?'':'none';
  document.querySelectorAll('.tabs .tab').forEach(function(b){ b.classList.toggle('active', b.getAttribute('data-tab')===name); });
}
function tblFilter(id){
  var q=document.getElementById(id+'-q').value.toLowerCase();
  var rows=document.querySelectorAll('#'+id+'-t tbody tr'), n=0;
  rows.forEach(function(r){var s=r.textContent.toLowerCase().indexOf(q)>-1; r.style.display=s?'':'none'; if(s)n++;});
  document.getElementById(id+'-count').textContent=n;
}
function colMenu(id){
  var m=document.getElementById(id+'-cols');
  var open=m.style.display==='block';
  document.querySelectorAll('.colmenu').forEach(function(x){x.style.display='none';});
  m.style.display=open?'none':'block';
}
function colToggle(tid,col,show){
  var t=document.getElementById(tid), d=show?'':'none';
  var th=t.querySelectorAll('thead th')[col]; if(th)th.style.display=d;
  t.querySelectorAll('tbody tr').forEach(function(r){ if(r.children[col]) r.children[col].style.display=d; });
}
document.addEventListener('click',function(e){
  if(!e.target.closest('.colpick')){ document.querySelectorAll('.colmenu').forEach(function(x){x.style.display='none';}); }
});
function tblSort(tid,col,th){
  var tb=document.querySelector('#'+tid+' tbody');
  var rows=[].slice.call(tb.querySelectorAll('tr'));
  var asc=th.getAttribute('data-dir')!=='asc';
  th.parentNode.querySelectorAll('th').forEach(function(x){x.removeAttribute('data-dir');});
  th.setAttribute('data-dir',asc?'asc':'desc');
  rows.sort(function(a,b){
    var x=a.children[col].getAttribute('data-v'); if(x===null)x=a.children[col].textContent;
    var y=b.children[col].getAttribute('data-v'); if(y===null)y=b.children[col].textContent;
    var nx=parseFloat(x),ny=parseFloat(y);
    var c=(!isNaN(nx)&&!isNaN(ny))?(nx-ny):(''+x).localeCompare(''+y);
    return asc?c:-c;
  });
  rows.forEach(function(r){tb.appendChild(r);});
}
</script>
'@)
    [void]$sb.AppendLine('</body></html>')

    $htmlDir = Join-Path (Join-Path $SourceFolder 'Report') 'html'
    if (-not (Test-Path $htmlDir)) { New-Item -Path $htmlDir -ItemType Directory -Force | Out-Null }
    $out = Join-Path $htmlDir "$(ConvertTo-AdLang "$(Get-OnPremAreaName -Area $Area -Language $script:AdLang) - Full report") $(Get-Date -Format 'yyyy-MM-dd_HH.mm.ss').html"
    [System.IO.File]::WriteAllText($out, (Convert-AdHtmlLang $sb.ToString()), [System.Text.UTF8Encoding]::new($false))
    Write-Host "  HTML report: $($sections.Count) maps, $($tableSections.Count) tables -> $out" -ForegroundColor DarkGreen
    $out
}
