function Build-OnPremSvgMaps {
    <#
        Maps (SVG) of one on-premises area, with the same look as the Entra ID
        maps and kept apart from them by name:
          -Area AD          Active Directory - Overview, Active Directory - Sites,
                            Active Directory - Users and computers
          -Area Servers     Servers - Overview, Servers - Windows servers, Servers - DHCP,
                            Servers - DNS, Servers - AD FS,
                            Servers - IIS, Servers - Web Application Proxy
          -Area SharePoint  SharePoint Server - Farm, SharePoint Server - Sites
        Only maps with data are built. One colour for every bar: the maps
        describe, they do not rate. Writes to <export>\Report\svg and returns the paths.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SourceFolder, [ValidateSet('AD', 'Servers', 'SharePoint')][string]$Area = 'AD')

    $d = Get-OnPremReportData -SourceFolder $SourceFolder
    $areaName = Get-OnPremAreaName -Area $Area
    if ($d.Areas -notcontains $Area) { Write-Host "No $areaName data in $SourceFolder - no maps built." -ForegroundColor Yellow; return }
    $AC = $script:AdC
    $facts = [pscustomobject]@{ Tenant = [pscustomobject]@{ Name = $d.Environment; Date = (Get-Date -Format 'yyyy-MM-dd'); ExportDate = $d.Collected } }
    $n = { param($v) Format-AdNum $v }
    $yn = { param($v) Format-OnPremYesNo $v }
    $out = [System.Collections.Generic.List[string]]::new()
    $W = 1400
    $save = { param($map, $bottom, $source, $label, $file) $p = Complete-AdMap -Map $map -Bottom $bottom -Source $source -MapLabel $label -FileName $file -SourceFolder $SourceFolder; if ($p) { $out.Add("$p") } }
    # a table that starts on its own panel title; returns the y below it
    $table = {
        param($map, [double]$y, [string]$title, [string]$right, $cols, $rows)
        Add-AdPanelTitle $map.Sb $map.X $y $title $right $map.Inner
        if (-not @($rows).Count) { Add-AdText $map.Sb $map.X ($y + 30) 'No data for this in the export.' 13 $AC.Muted; return ($y + 56) }
        (Add-AdTable $map.Sb $map.X ($y + 14) $cols @($rows) 32 12) + 34
    }
    $kpiRow = {
        param($map, [double]$y, $items)
        $items = @($items); if (-not $items.Count) { return $y }
        $gap = 16; $w = ($map.Inner - $gap * ($items.Count - 1)) / $items.Count
        for ($i = 0; $i -lt $items.Count; $i++) { Add-AdKpi $map.Sb ($map.X + $i * ($w + $gap)) $y $w 112 $items[$i][0] $items[$i][1] $items[$i][2] }
        $y + 112 + 26
    }

    # ---------- Servers - Overview ----------
    if ($Area -eq 'Servers') {
        $m = New-AdMap -Facts $facts -Area 'Servers' -Sub "Windows servers, DHCP, DNS, AD FS, IIS and Web Application Proxy · collected $($d.Collected)" -W $W -Product 'On-premises'
        $items = @()
        if ($d.HasServer) { $items += , @('Windows servers', (& $n $d.ServerInfo.Count), "$(& $n @($d.ServerInfo | Group-Object OperatingSystem).Count) operating systems") }
        if ($d.HasDhcp) { $items += , @('DHCP scopes', (& $n $d.DhcpScopes.Count), "$(& $n $d.DhcpServers.Count) DHCP server(s)") }
        if ($d.HasDns) { $items += , @('DNS zones', (& $n $d.Dns.Zones), "$(& $n $d.DnsServers.Count) DNS server(s)") }
        if ($d.HasAdfs) { $items += , @('AD FS relying parties', (& $n $d.RelyingPartyNames.Count), "$(& $n (@($d.AdfsFarm | Select-Object FederationServiceName -Unique).Count)) federation service(s)") }
        if ($d.HasIis) { $items += , @('IIS sites', (& $n $d.IisSites.Count), "$(& $n $d.IisAppPools.Count) application pools") }
        if ($d.HasWap) { $items += , @('WAP applications', (& $n @($d.WapApplications | Select-Object Name -Unique).Count), "$(& $n $d.WapServers.Count) WAP servers") }
        $y = & $kpiRow $m $m.Y @($items | Select-Object -First 4)
        if ($items.Count -gt 4) { $y = & $kpiRow $m ($y - 10) @($items | Select-Object -Skip 4) }
        $rows = @()
        foreach ($g in @($d.ServerInfo | Group-Object OperatingSystem | Sort-Object Count -Descending)) { $rows += , @('Windows servers', "$($g.Name)", "$(& $n $g.Count) server(s)") }
        foreach ($h in @($d.DhcpServers)) { $rows += , @('DHCP', "$($h.ServerName)", "$(& $n ([int]$h.ScopesIPv4 + [int]$h.ScopesIPv6)) scopes · authorized in AD: $(& $yn $h.AuthorizedInAD)") }
        foreach ($h in @($d.DnsServers)) { $rows += , @('DNS', "$($h.ServerName)", "$(& $n $h.Zones) zones · forwarders $(if ("$($h.Forwarders)") { $h.Forwarders } else { '-' })") }
        foreach ($f in @($d.AdfsFarm | Group-Object FederationServiceName)) { $rows += , @('AD FS', "$($f.Name)", "$(@($f.Group).Count) server(s) read") }
        foreach ($s0 in @($d.IisServers)) { $rows += , @('IIS', "$($s0.ComputerName)", "$($s0.IisVersion) · $(& $n $s0.Sites) web sites") }
        foreach ($w0 in @($d.WapServers)) { $rows += , @('Web Application Proxy', "$($w0.ComputerName)", "AD FS $($w0.AdfsUrl)") }
        $y = & $table $m $y 'Servers' '' @(@{ H = 'Area'; W = 280 }, @{ H = 'Item'; W = 560 }, @{ H = 'Value'; W = ($m.Inner - 840) }) $rows
        & $save $m $y 'ServerInfo, DhcpServers, DnsServers, AdfsFarm, IisServers, WapServers' 'Overview' 'Servers - Overview'
    }

    # ---------- Active Directory ----------
    if ($Area -eq 'AD') {
        $m = New-AdMap -Facts $facts -Area 'Active Directory' -Sub "Forest $($d.Forest.Name) · $(& $n $d.ADDomains.Count) domains · $(& $n $d.ADDomainControllers.Count) domain controllers" -W $W -Product 'On-premises'
        $y = & $kpiRow $m $m.Y @(@('Forest functional level', ("$($d.Forest.ForestMode)" -replace 'Windows', '' -replace 'Forest', ''), "schema version $($d.Forest.SchemaVersion)"), @('Domains', (& $n $d.ADDomains.Count), "root $($d.Forest.RootDomain)"), @('Sites', (& $n $d.ADSites.Count), "$(& $n $d.ADSubnets.Count) subnets"), @('Recycle Bin', "$($d.Forest.RecycleBin)", 'AD Recycle Bin'))
        $y = & $table $m $y 'Domains' "$(& $n $d.ADDomains.Count) domains" @(@{ H = 'Domain'; W = 300 }, @{ H = 'NetBIOS'; W = 130 }, @{ H = 'Functional level'; W = 200 }, @{ H = 'PDC emulator'; W = 330 }, @{ H = 'RID master'; W = ($m.Inner - 960) }) @($d.ADDomains | ForEach-Object { , @("$($_.Domain)", "$($_.NetBIOSName)", "$($_.DomainMode)", "$($_.PDCEmulator)", "$($_.RIDMaster)") })
        $dcRows = @($d.ADDomainControllers | Sort-Object Site, HostName | ForEach-Object { , @("$($_.Site)", "$($_.HostName)", "$($_.Domain)", "$($_.IPv4Address)", "$($_.OperatingSystem)", (& $yn $_.IsGlobalCatalog), "$($_.OperationMasterRoles)") })
        $y = & $table $m $y 'Domain controllers by site' "$(& $n $d.ADDomainControllers.Count) domain controllers" @(@{ H = 'Site'; W = 150 }, @{ H = 'Name'; W = 280 }, @{ H = 'Domain'; W = 220 }, @{ H = 'IP address'; W = 120 }, @{ H = 'Operating system'; W = 240 }, @{ H = 'GC'; W = 60 }, @{ H = 'FSMO roles'; W = ($m.Inner - 1070) }) $dcRows
        $y = & $table $m $y 'Sites and subnets' '' @(@{ H = 'Site'; W = 200 }, @{ H = 'Subnets'; W = 520 }, @{ H = 'Domain controllers'; W = ($m.Inner - 720) }) @($d.ADSites | Sort-Object Name | ForEach-Object { , @("$($_.Name)", "$($_.Subnets)", "$($_.DomainControllers)") })
        if ($d.ADSiteLinks.Count) { $y = & $table $m $y 'Site links' '' @(@{ H = 'Site link'; W = 300 }, @{ H = 'Replication cost'; W = 260; A = 'end' }, @{ H = 'Replication interval (min)'; W = 260; A = 'end' }, @{ H = 'Sites'; W = ($m.Inner - 820) }) @($d.ADSiteLinks | ForEach-Object { , @("$($_.Name)", "$($_.Cost)", "$($_.ReplicationInterval)", "$($_.Sites)") }) }
        $y = & $table $m $y 'Trusts' "$(& $n $d.ADTrusts.Count) trusts" @(@{ H = 'Domain'; W = 260 }, @{ H = 'Target'; W = 300 }, @{ H = 'Direction'; W = 160 }, @{ H = 'Type'; W = 140 }, @{ H = 'Forest trust'; W = 130 }, @{ H = 'Selective authentication'; W = ($m.Inner - 990) }) @($d.ADTrusts | ForEach-Object { , @("$($_.Domain)", "$($_.Target)", "$($_.Direction)", "$($_.TrustType)", (& $yn $_.ForestTransitive), (& $yn $_.SelectiveAuthentication)) })
        & $save $m $y 'ADForest, ADDomains, ADDomainControllers, ADSites, ADTrusts' 'Overview' 'Active Directory - Overview'

        # ---------- Sites ----------
        if ($d.ADSites.Count) {
            $m = New-AdMap -Facts $facts -Area 'Sites' -Sub "$(& $n $d.ADSites.Count) sites · $(& $n $d.ADSubnets.Count) subnets · $(& $n $d.ADSiteLinks.Count) site links" -W $W -Product 'On-premises'
            $y = & $kpiRow $m $m.Y @(@('Sites', (& $n $d.ADSites.Count), "$(& $n @($d.ADSites | Where-Object { "$($_.DomainControllers)" }).Count) with domain controllers"), @('Subnets', (& $n $d.ADSubnets.Count), "$(& $n @($d.ADSubnets | Where-Object { -not "$($_.Site)" }).Count) without a site"), @('Site links', (& $n $d.ADSiteLinks.Count), $(if ($d.ADSiteLinks.Count) { "replication cost $((@($d.ADSiteLinks | ForEach-Object { [int]$_.Cost } | Sort-Object -Unique)) -join ', ')" } else { '' })), @('Domain controllers', (& $n $d.ADDomainControllers.Count), "in $(& $n @($d.ADDomainControllers | Select-Object Site -Unique).Count) site(s)"))
            # diagram: the sites as cards, every site link as a node joined to its sites
            $sites = @($d.ADSites | Sort-Object Name)
            $links = @($d.ADSiteLinks | Sort-Object Name)
            $gap = 24; $cols = [math]::Max(1, [math]::Min(4, $sites.Count)); $cw = ($m.Inner - $gap * ($cols - 1)) / $cols; $ch = 128
            $pos = @{}
            Add-AdPanelTitle $m.Sb $m.X $y 'Sites and site links' 'lines join each site link to the sites that replicate over it' $m.Inner
            $top = $y + 22
            for ($i = 0; $i -lt $sites.Count; $i++) { $r = [math]::Floor($i / $cols); $c = $i % $cols; $pos["$($sites[$i].Name)"] = @{ X = $m.X + $c * ($cw + $gap); Y = $top + $r * ($ch + $gap) } }
            $siteRows = [math]::Ceiling($sites.Count / $cols)
            $ly = $top + $siteRows * ($ch + $gap) + 40
            $lw = 300; $lh = 78; $lcols = [math]::Max(1, [math]::Floor(($m.Inner + $gap) / ($lw + $gap)))
            $lpos = @()
            for ($i = 0; $i -lt $links.Count; $i++) { $r = [math]::Floor($i / $lcols); $c = $i % $lcols; $rowCount = [math]::Min($lcols, $links.Count - $r * $lcols); $x0 = $m.X + ($m.Inner - ($rowCount * $lw + ($rowCount - 1) * $gap)) / 2; $lpos += , @{ X = $x0 + $c * ($lw + $gap); Y = $ly + $r * ($lh + 34) } }
            # lines first, so the cards cover them
            for ($i = 0; $i -lt $links.Count; $i++) {
                $lp = $lpos[$i]
                foreach ($sn in @("$($links[$i].Sites)" -split ';\s*' | Where-Object { $_ })) {
                    $sp = $pos[$sn]; if (-not $sp) { continue }
                    [void]$m.Sb.AppendLine("<line x1='$([math]::Round($lp.X + $lw / 2, 1))' y1='$([math]::Round($lp.Y, 1))' x2='$([math]::Round($sp.X + $cw / 2, 1))' y2='$([math]::Round($sp.Y + $ch, 1))' stroke='$($AC.Light)' stroke-width='2'/>")
                }
            }
            foreach ($st in $sites) {
                $p0 = $pos["$($st.Name)"]
                $dcList = @("$($st.DomainControllers)" -split ';\s*' | Where-Object { $_ })
                $snList = @("$($st.Subnets)" -split ';\s*' | Where-Object { $_ })
                Add-AdCard $m.Sb $p0.X $p0.Y $cw $ch
                Add-AdRect $m.Sb $p0.X $p0.Y 6 $ch $AC.Primary 3
                Add-AdText $m.Sb ($p0.X + 20) ($p0.Y + 28) "$($st.Name)" 15 '' '700' 'start' ([int](($cw - 30) / 8))
                Add-AdText $m.Sb ($p0.X + 20) ($p0.Y + 48) "$(& $n $snList.Count) subnet(s) · $(& $n $dcList.Count) domain controller(s)" 12 $AC.Muted 'normal' 'start' ([int](($cw - 30) / 6.5))
                $ty = $p0.Y + 70
                foreach ($line in @($snList | Select-Object -First 2)) { Add-AdText $m.Sb ($p0.X + 20) $ty $line 12 '' 'normal' 'start' ([int](($cw - 30) / 6.8)); $ty += 18 }
                if ($snList.Count -gt 2) { Add-AdText $m.Sb ($p0.X + 20) $ty "+ $($snList.Count - 2) more" 12 $AC.Muted; $ty += 18 }
                if ($dcList.Count -and $ty -le $p0.Y + $ch - 12) { Add-AdText $m.Sb ($p0.X + 20) $ty "DC: $(($dcList | ForEach-Object { ($_ -split '\.')[0] }) -join ', ')" 12 $AC.Muted 'normal' 'start' ([int](($cw - 30) / 6.8)) }
            }
            for ($i = 0; $i -lt $links.Count; $i++) {
                $lp = $lpos[$i]; $l = $links[$i]
                Add-AdRect $m.Sb $lp.X $lp.Y $lw $lh $AC.BlueSoft 20 $AC.Light
                Add-AdText $m.Sb ($lp.X + $lw / 2) ($lp.Y + 24) "$($l.Name)" 13 $AC.PrimaryDark '700' 'middle' 38
                Add-AdText $m.Sb ($lp.X + $lw / 2) ($lp.Y + 45) "Replication interval $($l.ReplicationInterval) min" 12 $AC.Text 'normal' 'middle'
                Add-AdText $m.Sb ($lp.X + $lw / 2) ($lp.Y + 64) "Replication cost $($l.Cost)" 12 $AC.Muted 'normal' 'middle'
            }
            $y = $(if ($links.Count) { $lpos[-1].Y + $lh + 40 } else { $top + $siteRows * ($ch + $gap) + 16 })
            if ($links.Count) {
                Add-AdText $m.Sb $m.X ($y - 8) 'Replication interval: how often changes replicate between the sites, in minutes (default 180). Replication cost: a number without unit; when there are several paths between two sites, the link with the lowest cost is used (default 100).' 12 $AC.Muted
                $y += 30
            }
            $y = & $table $m $y 'Subnets per site' "$(& $n $d.ADSubnets.Count) subnets" @(@{ H = 'Subnet'; W = 260 }, @{ H = 'Site'; W = 260 }, @{ H = 'Location'; W = 300 }, @{ H = 'Description'; W = ($m.Inner - 820) }) @($d.ADSubnets | Sort-Object Site, Name | ForEach-Object { , @("$($_.Name)", $(if ("$($_.Site)") { "$($_.Site)" } else { '(no site)' }), "$($_.Location)", "$($_.Description)") })
            $y = & $table $m $y 'Site links' '' @(@{ H = 'Site link'; W = 300 }, @{ H = 'Replication cost'; W = 260; A = 'end' }, @{ H = 'Replication interval (min)'; W = 260; A = 'end' }, @{ H = 'Sites'; W = ($m.Inner - 820) }) @($links | ForEach-Object { , @("$($_.Name)", "$($_.Cost)", "$($_.ReplicationInterval)", "$($_.Sites)") })
            & $save $m $y 'ADSites, ADSubnets, ADSiteLinks, ADDomainControllers' 'Sites' 'Active Directory - Sites'
        }

        # ---------- Users and computers ----------
        $u = $d.Users
        $m = New-AdMap -Facts $facts -Area 'Users and computers' -Sub "$(& $n $u.Total) user accounts · $(& $n $d.ADComputers.Count) computer accounts · $(& $n $d.ADGroups.Count) groups" -W $W -Product 'On-premises'
        $y = & $kpiRow $m $m.Y @(@('User accounts', (& $n $u.Total), "$(& $n $u.Enabled) enabled · $(& $n $u.Disabled) disabled"), @('Computer accounts', (& $n $d.ADComputers.Count), "$(& $n $d.ComputersEnabled) enabled"), @('Groups', (& $n $d.ADGroups.Count), "$(& $n @($d.ADGroups | Where-Object { [int]$_.MemberCount -eq 0 }).Count) without direct members"), @('Organizational units', (& $n $d.ADOUs.Count), "$(& $n $d.ADGPOs.Count) Group Policy objects"))
        $half = ($m.Inner - 24) / 2
        Add-AdCard $m.Sb $m.X $y $half 250
        Add-AdText $m.Sb ($m.X + 20) ($y + 32) 'Enabled user accounts by last logon' 15 '' '700'
        $by = $y + 52
        foreach ($b in @(@('Last 90 days', $u.Logon90), @('More than 90 days ago', $u.LogonOlder), @('Never logged on', $u.Never))) {
            Add-AdBarRow $m.Sb ($m.X + 20) $by ($half - 40) $b[0] (& $n $b[1]) $(if ($u.Enabled) { 100 * $b[1] / $u.Enabled } else { 0 }); $by += 40
        }
        Add-AdText $m.Sb ($m.X + 20) ($y + 232) 'lastLogonTimestamp replicates with up to 14 days of delay' 12 $AC.Muted
        Add-AdCard $m.Sb ($m.X + $half + 24) $y $half 250
        Add-AdText $m.Sb ($m.X + $half + 44) ($y + 32) 'Account properties' 15 '' '700'
        $by = $y + 52
        foreach ($b in @(@('Password never expires (enabled)', $u.PwdNeverExpires, $u.Enabled), @('With a service principal name', $u.WithSpn, $u.Total), @('With adminCount = 1', $u.AdminCount, $u.Total))) {
            Add-AdBarRow $m.Sb ($m.X + $half + 44) $by ($half - 40) $b[0] (& $n $b[1]) $(if ($b[2]) { 100 * $b[1] / $b[2] } else { 0 }); $by += 40
        }
        $y += 276
        $osRows = @($d.ADComputers | Group-Object { if ("$($_.OperatingSystem)") { "$($_.OperatingSystem)" } else { '(none)' } } | Sort-Object Count -Descending)
        Add-AdPanelTitle $m.Sb $m.X $y 'Computer accounts per operating system' "$(& $n $d.ADComputers.Count) accounts" $m.Inner
        $y += 18
        $max = [math]::Max(1, (@($osRows | ForEach-Object { $_.Count }) | Measure-Object -Maximum).Maximum)
        foreach ($g in ($osRows | Select-Object -First 15)) { Add-AdBarRow $m.Sb $m.X $y $m.Inner "$($g.Name)" "$(& $n $g.Count)" (100 * $g.Count / $max); $y += 38 }
        $y += 20
        $scope = @($d.ADGroups | Group-Object GroupScope | Sort-Object Name | ForEach-Object { , @("$($_.Name)", (& $n @($_.Group | Where-Object { "$($_.GroupCategory)" -eq 'Security' }).Count), (& $n @($_.Group | Where-Object { "$($_.GroupCategory)" -eq 'Distribution' }).Count), (& $n $_.Count)) })
        $y = & $table $m $y 'Groups by scope and type' '' @(@{ H = 'Scope'; W = 400 }, @{ H = 'Security'; W = 300; A = 'end' }, @{ H = 'Distribution'; W = 300; A = 'end' }, @{ H = 'Total'; W = ($m.Inner - 1000); A = 'end' }) $scope
        $pg = @($d.ADPrivilegedMembers | Group-Object Domain, Group | ForEach-Object { $mem = @($_.Group | Where-Object { "$($_.Member)" }); , @("$(@($_.Group)[0].Group)", "$(@($_.Group)[0].Domain)", (& $n $mem.Count), (($mem | ForEach-Object { "$($_.Member)" }) -join ', ')) })
        $y = & $table $m $y 'Privileged groups (direct members)' 'built-in administrative groups' @(@{ H = 'Group'; W = 280 }, @{ H = 'Domain'; W = 260 }, @{ H = 'Members'; W = 100; A = 'end' }, @{ H = 'Member names'; W = ($m.Inner - 640) }) $pg
        & $save $m $y 'ADUsers, ADComputers, ADGroups, ADOUs, ADPrivilegedMembers' 'Users and computers' 'Active Directory - Users and computers'
    }

    # ---------- Windows servers ----------
    if ($Area -eq 'Servers' -and $d.HasServer) {
        $m = New-AdMap -Facts $facts -Area 'Windows servers' -Sub "$(& $n $d.ServerInfo.Count) documented servers" -W $W -Product 'On-premises'
        $mem = ($d.ServerInfo | Measure-Object -Property MemoryGB -Sum).Sum
        $lp = ($d.ServerInfo | Measure-Object -Property LogicalProcessors -Sum).Sum
        $size = ($d.ServerDisks | Measure-Object -Property SizeGB -Sum).Sum; $free = ($d.ServerDisks | Measure-Object -Property FreeGB -Sum).Sum
        $y = & $kpiRow $m $m.Y @(@('Servers', (& $n $d.ServerInfo.Count), "$(& $n @($d.ServerInfo | Group-Object OperatingSystem).Count) operating systems"), @('Logical processors', (& $n $lp), 'in total'), @('Memory', "$(& $n $mem) GB", 'in total'), @('Disk', "$(& $n $size) GB", "$(& $n $free) GB free"))
        $rows = @($d.ServerInfo | Sort-Object ComputerName | ForEach-Object {
                $cn = "$($_.ComputerName)"
                $ds = @($d.ServerDisks | Where-Object { "$($_.ComputerName)" -eq $cn })
                , @($cn, "$($_.OperatingSystem)", "$($_.DomainRole)", "$($_.LogicalProcessors)", "$($_.MemoryGB)", "$(& $n (($ds | Measure-Object -Property SizeGB -Sum).Sum)) / $(& $n (($ds | Measure-Object -Property FreeGB -Sum).Sum))",
                    (& $n @($d.ServerRoles | Where-Object { "$($_.ComputerName)" -eq $cn }).Count), (& $n @($d.ServerSoftware | Where-Object { "$($_.ComputerName)" -eq $cn }).Count), "$($_.LastBootUpTime)")
            })
        $y = & $table $m $y 'Servers' '' @(@{ H = 'Server'; W = 170 }, @{ H = 'Operating system'; W = 300 }, @{ H = 'Role'; W = 170 }, @{ H = 'CPU'; W = 70; A = 'end' }, @{ H = 'GB RAM'; W = 90; A = 'end' }, @{ H = 'Disk GB / free'; W = 150; A = 'end' }, @{ H = 'Roles'; W = 80; A = 'end' }, @{ H = 'Programs'; W = 100; A = 'end' }, @{ H = 'Last boot'; W = ($m.Inner - 1130) }) $rows
        $net = @($d.ServerNetwork | Sort-Object ComputerName | ForEach-Object { , @("$($_.ComputerName)", "$($_.IPAddress)", "$($_.Gateway)", "$($_.DnsServers)", (& $yn $_.DhcpEnabled)) })
        $y = & $table $m $y 'Network' '' @(@{ H = 'Server'; W = 170 }, @{ H = 'IP address'; W = 380 }, @{ H = 'Gateway'; W = 200 }, @{ H = 'DNS servers'; W = 370 }, @{ H = 'DHCP'; W = ($m.Inner - 1120) }) $net
        $roleRows = @($d.ServerRoles | Where-Object { [int]$_.ParentId -eq 0 } | Group-Object Name | Sort-Object Count -Descending | ForEach-Object { , @("$($_.Name)", (& $n $_.Count), (($_.Group | ForEach-Object { "$($_.ComputerName)" }) -join ', ')) })
        $y = & $table $m $y 'Installed roles and features (top level)' '' @(@{ H = 'Role or feature'; W = 420 }, @{ H = 'Servers'; W = 100; A = 'end' }, @{ H = 'On'; W = ($m.Inner - 520) }) $roleRows
        & $save $m $y 'ServerInfo, ServerDisks, ServerNetwork, ServerRoles, ServerSoftware' 'Windows servers' 'Servers - Windows servers'
    }

    # ---------- DHCP ----------
    if ($Area -eq 'Servers' -and $d.HasDhcp) {
        $h = $d.Dhcp
        $dyn = { param($v) switch ("$v") { 'OnClientRequest' { 'On client request' } default { "$v" } } }
        $m = New-AdMap -Facts $facts -Area 'DHCP' -Sub "$(& $n $d.DhcpServers.Count) DHCP server(s) · $(& $n ($h.ScopesV4 + $h.ScopesV6)) scopes · $(& $n $h.Reservations) reservations" -W $W -Product 'On-premises'
        $y = & $kpiRow $m $m.Y @(@('DHCP servers', (& $n $d.DhcpServers.Count), "$(& $n $h.Authorized) authorized in AD"), @('Scopes', (& $n ($h.ScopesV4 + $h.ScopesV6)), "$(& $n $h.ScopesV4) IPv4 · $(& $n $h.ScopesV6) IPv6 · $(& $n $h.Active) active"), @('IPv4 addresses in use', (& $n $h.InUse), "of $(& $n $h.Addresses) in the scopes · $(Format-AdPct $h.InUse $h.Addresses)"), @('Reservations', (& $n $h.Reservations), "$(& $n $h.Failover) failover relationship(s)"))
        $v4 = @($d.DhcpScopes | Where-Object { "$($_.Family)" -eq 'IPv4' } | Sort-Object { [double]$_.PercentInUse } -Descending)
        if ($v4.Count) {
            Add-AdPanelTitle $m.Sb $m.X $y 'Use per IPv4 scope' 'addresses in use of the addresses in the scope' $m.Inner
            $y += 18
            foreach ($sc in ($v4 | Select-Object -First 25)) {
                Add-AdBarRow $m.Sb $m.X $y $m.Inner "$($sc.Scope) · $($sc.Name) · $($sc.ComputerName)" "$(& $n $sc.InUse) of $(& $n ([double]$sc.InUse + [double]$sc.Free)) · $($sc.PercentInUse) %" ([double]$sc.PercentInUse)
                $y += 38
            }
            if ($v4.Count -gt 25) { Add-AdText $m.Sb $m.X ($y + 4) "+ $($v4.Count - 25) more scopes in the table below" 12 $AC.Muted; $y += 20 }
            $y += 24
        }
        $y = & $table $m $y 'DHCP servers' '' @(@{ H = 'Server'; W = 230 }, @{ H = 'Authorized in AD'; W = 150 }, @{ H = 'Version'; W = 80 }, @{ H = 'Audit log'; W = 140 }, @{ H = 'Conflict detection'; W = 160; A = 'end' }, @{ H = 'Dynamic DNS'; W = 190 }, @{ H = 'DNS registration account'; W = ($m.Inner - 950) }) @($d.DhcpServers | Sort-Object ServerName | ForEach-Object { , @("$($_.ServerName)", (& $yn $_.AuthorizedInAD), "$($_.Version)", (& $yn $_.AuditLogEnabled), "$($_.ConflictDetectionAttempts)", (& $dyn $_.DnsDynamicUpdates), $(if ("$($_.DnsCredentialAccount)") { "$($_.DnsCredentialAccount)" } else { 'not set' })) })
        $y = & $table $m $y 'Scopes' '' @(@{ H = 'Scope'; W = 140 }, @{ H = 'Name'; W = 170 }, @{ H = 'Range'; W = 220 }, @{ H = 'Exclusions'; W = 160 }, @{ H = 'Lease'; W = 190 }, @{ H = 'State'; W = 80 }, @{ H = 'Router'; W = 100 }, @{ H = 'DNS servers'; W = ($m.Inner - 1060) }) @($d.DhcpScopes | Sort-Object ComputerName, Family, Scope | ForEach-Object { , @("$($_.Scope)", "$($_.Name)", $(if ("$($_.StartRange)") { "$($_.StartRange) - $($_.EndRange)" } else { "$($_.Family)" }), "$($_.Exclusions)", "$($_.LeaseDuration)", "$($_.State)", "$($_.Router)", "$($_.DnsServers)") })
        if ($d.DhcpFailover.Count) { $y = & $table $m $y 'Failover relationships' '' @(@{ H = 'Relationship'; W = 260 }, @{ H = 'Server'; W = 200 }, @{ H = 'Partner'; W = 240 }, @{ H = 'Mode'; W = 140 }, @{ H = 'Role'; W = 100 }, @{ H = 'State'; W = 160 }, @{ H = 'Scopes'; W = ($m.Inner - 1100) }) @($d.DhcpFailover | ForEach-Object { , @("$($_.Name)", "$($_.ComputerName)", "$($_.PartnerServer)", "$($_.Mode)", "$($_.ServerRole)", "$($_.State)", "$($_.Scopes)") }) }
        if ($d.DhcpReservations.Count) { $y = & $table $m $y 'Reservations' "$(& $n $d.DhcpReservations.Count) reservations$(if ($d.DhcpReservations.Count -gt 60) { ' · the first 60' })" @(@{ H = 'Scope'; W = 200 }, @{ H = 'IP address'; W = 200 }, @{ H = 'Name'; W = 300 }, @{ H = 'Client ID'; W = 260 }, @{ H = 'Description'; W = ($m.Inner - 960) }) @($d.DhcpReservations | Sort-Object Scope, IPAddress | Select-Object -First 60 | ForEach-Object { , @("$($_.Scope)", "$($_.IPAddress)", "$($_.Name)", "$($_.ClientId)", "$($_.Description)") }) }
        & $save $m $y 'DhcpServers, DhcpScopes, DhcpReservations, DhcpFailover' 'DHCP' 'Servers - DHCP'
    }

    # ---------- DNS ----------
    if ($Area -eq 'Servers' -and $d.HasDns) {
        $z = $d.Dns
        $m = New-AdMap -Facts $facts -Area 'DNS' -Sub "$(& $n $d.DnsServers.Count) DNS server(s) · $(& $n $z.Zones) zones · $(& $n $z.Conditional) conditional forwarders" -W $W -Product 'On-premises'
        $y = & $kpiRow $m $m.Y @(@('DNS servers', (& $n $d.DnsServers.Count), "$(@($d.DnsServers)[0].Version)"), @('Zones', (& $n $z.Zones), "$(& $n ($z.Zones - $z.Reverse)) forward · $(& $n $z.Reverse) reverse"), @('AD-integrated zones', (& $n $z.AdIntegrated), "$(& $n $z.Signed) signed with DNSSEC"), @('Conditional forwarders', (& $n $z.Conditional), "$(& $n @($d.DnsServers | Where-Object { "$($_.Forwarders)" }).Count) server(s) with forwarders"))
        $y = & $table $m $y 'DNS servers' '' @(@{ H = 'Server'; W = 240 }, @{ H = 'Recursion'; W = 100 }, @{ H = 'Forwarders'; W = 260 }, @{ H = 'Root hints'; W = 100 }, @{ H = 'Scavenging'; W = 150 }, @{ H = 'DNSSEC validation'; W = 150 }, @{ H = 'Block list'; W = ($m.Inner - 1000) }) @($d.DnsServers | Sort-Object ServerName | ForEach-Object { , @("$($_.ServerName)", (& $yn $_.RecursionEnabled), "$($_.Forwarders)", (& $yn $_.UseRootHints), "$(& $yn $_.ScavengingEnabled)$(if ("$($_.ScavengingInterval)") { " · $($_.ScavengingInterval)" })", (& $yn $_.DnsSecValidation), "$(& $yn $_.BlockListEnabled)$(if ("$($_.BlockList)") { " · $($_.BlockList)" })") })
        # a zone that several servers hold (AD-integrated) is one row, with the servers named
        $zoneRows = @($d.DnsZones | Group-Object Zone | Sort-Object { "$(@($_.Group)[0].Lookup)" }, Name | ForEach-Object {
                $f0 = @($_.Group)[0]
                , @("$($_.Name)", "$($f0.ZoneType)", (& $yn $f0.AdIntegrated), "$($f0.ReplicationScope)", "$($f0.DynamicUpdate)", (& $yn $f0.Signed), "$(& $yn $f0.AgingEnabled)$(if ("$($f0.NoRefreshInterval)") { " · $($f0.NoRefreshInterval) / $($f0.RefreshInterval)" })", (($_.Group | ForEach-Object { ("$($_.ComputerName)" -split '\.')[0] } | Sort-Object -Unique) -join ', '))
            })
        $y = & $table $m $y 'Zones' "$(& $n $z.Zones) zones" @(@{ H = 'Zone'; W = 300 }, @{ H = 'Type'; W = 100 }, @{ H = 'AD-integrated'; W = 120 }, @{ H = 'Replication'; W = 120 }, @{ H = 'Dynamic updates'; W = 170 }, @{ H = 'Signed'; W = 80 }, @{ H = 'Aging (no-refresh / refresh)'; W = 230 }, @{ H = 'Servers'; W = ($m.Inner - 1120) }) $zoneRows
        $fw = @($d.DnsForwarders | Group-Object Type, Zone | ForEach-Object { $f0 = @($_.Group)[0]; , @("$($f0.Type)", $(if ("$($f0.Zone)") { "$($f0.Zone)" } else { '(all other names)' }), "$($f0.Addresses)", "$($f0.TimeoutSeconds)", "$($f0.ReplicationScope)", (($_.Group | ForEach-Object { ("$($_.ComputerName)" -split '\.')[0] } | Sort-Object -Unique) -join ', ')) })
        $y = & $table $m $y 'Forwarders and conditional forwarders' '' @(@{ H = 'Type'; W = 130 }, @{ H = 'Zone'; W = 300 }, @{ H = 'Addresses'; W = 330 }, @{ H = 'Timeout (s)'; W = 110; A = 'end' }, @{ H = 'Replication'; W = 140 }, @{ H = 'Servers'; W = ($m.Inner - 1010) }) $fw
        & $save $m $y 'DnsServers, DnsZones, DnsForwarders' 'DNS' 'Servers - DNS'
    }

    # ---------- AD FS ----------
    if ($Area -eq 'Servers' -and $d.HasAdfs) {
        $m = New-AdMap -Facts $facts -Area 'AD FS' -Sub "$(& $n $d.RelyingPartyNames.Count) relying party trusts" -W $W -Product 'On-premises'
        $y = $m.Y
        foreach ($farm in @($d.AdfsFarm | Group-Object FederationServiceName)) {
            $f = @($farm.Group)[0]
            $first = "$($f.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $first }) }
            $rp = & $of $d.AdfsRelyingParties
            $y = & $kpiRow $m $y @(@('Federation service', "$($f.FederationServiceName)", "farm behavior level $($f.FarmBehaviorLevel)"), @('Relying parties', (& $n $rp.Count), "$(& $n @($rp | Where-Object { "$($_.Enabled)" -eq 'True' }).Count) enabled"), @('Servers in the farm', (& $n (@(& $of $d.AdfsNodes).Count)), "$($f.OperatingSystem)"), @('Service account', "$($f.ServiceAccount)", "HTTPS port $($f.HttpsPort)"))
            $y = & $table $m $y 'Servers in the farm' '' @(@{ H = 'Server'; W = 600 }, @{ H = 'Behavior level'; W = 200 }, @{ H = 'Last heartbeat'; W = ($m.Inner - 800) }) @(& $of $d.AdfsNodes | ForEach-Object { , @("$($_.Server)", "$($_.BehaviorLevel)", "$($_.LastHeartbeat)") })
            $y = & $table $m $y 'Certificates' '' @(@{ H = 'Type'; W = 260 }, @{ H = 'Primary'; W = 100 }, @{ H = 'Subject'; W = 500 }, @{ H = 'Valid from'; W = 200 }, @{ H = 'Valid to'; W = ($m.Inner - 1060) }) @(& $of $d.AdfsCertificates | ForEach-Object { , @("$($_.CertificateType)", (& $yn $_.IsPrimary), "$($_.Subject)", "$($_.NotBefore)", "$($_.NotAfter)") })
            $y = & $table $m $y 'Relying party trusts' '' @(@{ H = 'Name'; W = 380 }, @{ H = 'Enabled'; W = 100 }, @{ H = 'Access control policy'; W = 260 }, @{ H = 'Identifier'; W = 420 }, @{ H = 'Rules'; W = ($m.Inner - 1160); A = 'end' }) @($rp | Sort-Object Name | ForEach-Object { , @("$($_.Name)", (& $yn $_.Enabled), "$($_.AccessControlPolicy)", "$($_.Identifier)", "$($_.IssuanceTransformRules)") })
            $y = & $table $m $y 'Claims provider trusts' '' @(@{ H = 'Name'; W = 380 }, @{ H = 'Enabled'; W = 100 }, @{ H = 'Identifier'; W = ($m.Inner - 480) }) @(& $of $d.AdfsClaimsProviders | ForEach-Object { , @("$($_.Name)", (& $yn $_.Enabled), "$($_.Identifier)") })
        }
        & $save $m $y 'AdfsFarm, AdfsNodes, AdfsCertificates, AdfsRelyingParties, AdfsClaimsProviders' 'AD FS' 'Servers - AD FS'
    }

    # ---------- IIS ----------
    if ($Area -eq 'Servers' -and $d.HasIis) {
        $m = New-AdMap -Facts $facts -Area 'IIS' -Sub "$(& $n $d.IisServers.Count) IIS servers · $(& $n $d.IisSites.Count) sites · $(& $n $d.IisAppPools.Count) application pools" -W $W -Product 'On-premises'
        $y = $m.Y
        foreach ($s in @($d.IisServers | Sort-Object ComputerName)) {
            $cn = "$($s.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $cn }) }
            $y = & $table $m $y "$cn · IIS sites" "$($s.IisVersion)" @(@{ H = 'Site'; W = 240 }, @{ H = 'State'; W = 100 }, @{ H = 'Application pool'; W = 200 }, @{ H = 'Physical path'; W = 330 }, @{ H = 'Bindings'; W = ($m.Inner - 870) }) @(& $of $d.IisSites | Sort-Object Id | ForEach-Object { , @("$($_.Site)", "$($_.State)", "$($_.ApplicationPool)", "$($_.PhysicalPath)", "$($_.Bindings)") })
            $https = @(& $of $d.IisBindings | Where-Object { "$($_.Protocol)" -eq 'https' })
            if ($https.Count) { $y = & $table $m $y "$cn · HTTPS certificates" '' @(@{ H = 'Site'; W = 240 }, @{ H = 'Host name'; W = 300 }, @{ H = 'Port'; W = 80; A = 'end' }, @{ H = 'Certificate'; W = 420 }, @{ H = 'Valid to'; W = ($m.Inner - 1040) }) @($https | ForEach-Object { , @("$($_.Site)", "$($_.HostName)", "$($_.Port)", "$($_.CertificateSubject)", "$($_.CertificateNotAfter)") }) }
            $y = & $table $m $y "$cn · application pools" '' @(@{ H = 'Pool'; W = 240 }, @{ H = '.NET CLR'; W = 120 }, @{ H = 'Pipeline'; W = 140 }, @{ H = 'Identity'; W = 320 }, @{ H = 'Start mode'; W = 140 }, @{ H = 'Sites'; W = ($m.Inner - 960) }) @(& $of $d.IisAppPools | Sort-Object ApplicationPool | ForEach-Object { , @("$($_.ApplicationPool)", "$($_.RuntimeVersion)", "$($_.PipelineMode)", $(if ("$($_.UserName)") { "$($_.Identity) ($($_.UserName))" } else { "$($_.Identity)" }), "$($_.StartMode)", "$($_.Sites)") })
        }
        & $save $m $y 'IisServers, IisSites, IisBindings, IisAppPools' 'IIS' 'Servers - IIS'
    }

    # ---------- Web Application Proxy ----------
    if ($Area -eq 'Servers' -and $d.HasWap) {
        $apps = @($d.WapApplications | Sort-Object Name -Unique)
        $m = New-AdMap -Facts $facts -Area 'Web Application Proxy' -Sub "$(& $n $d.WapServers.Count) WAP servers · $(& $n $apps.Count) published applications" -W $W -Product 'On-premises'
        $y = & $kpiRow $m $m.Y @(@('WAP servers', (& $n $d.WapServers.Count), "$(@($d.WapServers)[0].OperatingSystem)"), @('Published applications', (& $n $apps.Count), "$(& $n @($apps | Where-Object { "$($_.PreAuthentication)" -eq 'ADFS' }).Count) with AD FS pre-authentication"), @('AD FS address', ("$(@($d.WapServers)[0].AdfsUrl)" -replace '^https?://', '' -replace '/.*$', ''), 'used by the proxy'))
        $y = & $table $m $y 'WAP servers' '' @(@{ H = 'Server'; W = 240 }, @{ H = 'AD FS address'; W = 420 }, @{ H = 'Connected servers'; W = 400 }, @{ H = 'Operating system'; W = ($m.Inner - 1060) }) @($d.WapServers | ForEach-Object { , @("$($_.ComputerName)", "$($_.AdfsUrl)", "$($_.ConnectedServers)", "$($_.OperatingSystem)") })
        $y = & $table $m $y 'Published applications' '' @(@{ H = 'Application'; W = 240 }, @{ H = 'External URL'; W = 340 }, @{ H = 'Backend URL'; W = 340 }, @{ H = 'Pre-authentication'; W = 170 }, @{ H = 'Certificate valid to'; W = ($m.Inner - 1090) }) @($apps | ForEach-Object { , @("$($_.Name)", "$($_.ExternalUrl)", "$($_.BackendServerUrl)", "$($_.PreAuthentication)", "$($_.CertificateNotAfter)") })
        & $save $m $y 'WapServers, WapApplications' 'Web Application Proxy' 'Servers - Web Application Proxy'
    }

    # ---------- SharePoint Server ----------
    if ($Area -eq 'SharePoint') {
        $f = @($d.SPFarm)[0]
        $m = New-AdMap -Facts $facts -Area 'SharePoint Server' -Sub "Build $($f.BuildVersion) · $(& $n $d.SPServers.Count) servers · $(& $n $d.SPWebApplications.Count) web applications" -W $W -Product 'On-premises'
        $dbGb = ($d.SPContentDatabases | Measure-Object -Property SizeGB -Sum).Sum
        $y = & $kpiRow $m $m.Y @(@('Servers in the farm', (& $n $d.SPServers.Count), "build $($f.BuildVersion)"), @('Web applications', (& $n $d.SPWebApplications.Count), "$(& $n $d.SPAlternateUrls.Count) alternate access mappings"), @('Content databases', (& $n $d.SPContentDatabases.Count), "$(& $n $dbGb) GB in total"), @('Site collections', (& $n $d.SPSites.Count), "$(& $n $d.SPServiceApplications.Count) service applications"))
        $y = & $table $m $y 'Servers in the farm' "configuration database $($f.ConfigurationDatabase) on $($f.DatabaseServer)" @(@{ H = 'Server'; W = 420 }, @{ H = 'Role (MinRole)'; W = 300 }, @{ H = 'Status'; W = 200 }, @{ H = 'Services online'; W = ($m.Inner - 920); A = 'end' }) @($d.SPServers | Sort-Object Server | ForEach-Object { $sv = "$($_.Server)"; , @($sv, "$($_.Role)", "$($_.Status)", (& $n @($d.SPServiceInstances | Where-Object { "$($_.Server)" -eq $sv }).Count)) })
        $y = & $table $m $y 'Web applications' '' @(@{ H = 'Web application'; W = 300 }, @{ H = 'URL'; W = 380 }, @{ H = 'Application pool'; W = 300 }, @{ H = 'Databases'; W = 120; A = 'end' }, @{ H = 'Site collections'; W = ($m.Inner - 1100); A = 'end' }) @($d.SPWebApplications | Sort-Object Url | ForEach-Object { $wn = "$($_.WebApplication)"; , @($wn, "$($_.Url)", "$($_.ApplicationPool)", "$($_.ContentDatabases)", (& $n (($d.SPContentDatabases | Where-Object { "$($_.WebApplication)" -eq $wn } | Measure-Object -Property Sites -Sum).Sum))) })
        $y = & $table $m $y 'Content databases' '' @(@{ H = 'Database'; W = 380 }, @{ H = 'Server'; W = 300 }, @{ H = 'Web application'; W = 320 }, @{ H = 'Sites'; W = 120; A = 'end' }, @{ H = 'GB'; W = ($m.Inner - 1120); A = 'end' }) @($d.SPContentDatabases | Sort-Object Database | ForEach-Object { , @("$($_.Database)", "$($_.Server)", "$($_.WebApplication)", "$($_.Sites)", "$($_.SizeGB)") })
        $y = & $table $m $y 'Service applications' '' @(@{ H = 'Service application'; W = 480 }, @{ H = 'Type'; W = 480 }, @{ H = 'Status'; W = ($m.Inner - 960) }) @($d.SPServiceApplications | Sort-Object ServiceApplication | ForEach-Object { , @("$($_.ServiceApplication)", "$($_.Type)", "$($_.Status)") })
        & $save $m $y 'SPFarm, SPServers, SPWebApplications, SPContentDatabases, SPServiceApplications' 'Farm' 'SharePoint Server - Farm'
        if ($d.SPSites.Count) {
            $m = New-AdMap -Facts $facts -Area 'SharePoint Server' -Sub "$(& $n $d.SPSites.Count) site collections" -W $W -Product 'On-premises'
            $big = @($d.SPSites | Sort-Object { [double]$_.SizeGB } -Descending)
            $max = [math]::Max(0.01, [double]$big[0].SizeGB)
            Add-AdPanelTitle $m.Sb $m.X $m.Y 'Site collections by size' "$(& $n ($d.SPSites | Measure-Object -Property SizeGB -Sum).Sum) GB in total" $m.Inner
            $y = $m.Y + 18
            foreach ($st in ($big | Select-Object -First 20)) { Add-AdBarRow $m.Sb $m.X $y $m.Inner "$($st.Url)" "$($st.SizeGB) GB" (100 * [double]$st.SizeGB / $max); $y += 38 }
            $y += 20
            $y = & $table $m $y 'Site collections' '' @(@{ H = 'URL'; W = 520 }, @{ H = 'Owner'; W = 260 }, @{ H = 'Database'; W = 260 }, @{ H = 'GB'; W = 100; A = 'end' }, @{ H = 'Last modified'; W = ($m.Inner - 1140) }) @($d.SPSites | Sort-Object Url | Select-Object -First 200 | ForEach-Object { , @("$($_.Url)", "$($_.Owner)", "$($_.ContentDatabase)", "$($_.SizeGB)", "$($_.LastModified)") })
            & $save $m $y 'SPSites' 'Sites' 'SharePoint Server - Sites'
        }
    }
    Write-Host "  $areaName maps: $($out.Count)" -ForegroundColor DarkGreen
    @($out)
}
