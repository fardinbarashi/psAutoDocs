function Export-OnPremDhcp {
    <#
        DHCP: reads the DHCP Server role on each DHCP server (this computer or
        through PowerShell remoting) with the DhcpServer module. Read-only:
        only Get-Dhcp* cmdlets.
        Datasets (ComputerName first):
          DhcpServers       authorization in AD, version, conflict detection,
                            audit log, dynamic DNS update settings, the account
                            used for DNS registrations, server options
          DhcpScopes        IPv4 and IPv6 scopes with range, exclusions, lease
                            time, use (free / in use / reserved / percent),
                            router, DNS servers, domain name and failover
          DhcpReservations  reservations per scope
          DhcpExclusions    exclusion ranges per scope
          DhcpFailover      failover relationships
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        if (-not (Get-Command -Name Get-DhcpServerv4Scope -ErrorAction SilentlyContinue)) {
            try { Import-Module DhcpServer -ErrorAction Stop }
            catch { throw "The DhcpServer module is not on this server - the DHCP Server role or its management tools are not installed here." }
        }
        # a lease time or interval as text: 8 d, 1 d 12 h, 30 min
        $span = {
            param($t)
            if ($null -eq $t -or "$t" -eq '') { return '' }
            try { $ts = [timespan]$t } catch { return "$t" }
            if ($ts -eq [timespan]::MaxValue) { return 'Unlimited' }
            $p = @(); if ($ts.Days) { $p += "$($ts.Days) d" }; if ($ts.Hours) { $p += "$($ts.Hours) h" }; if ($ts.Minutes) { $p += "$($ts.Minutes) min" }
            if (-not $p) { $p += "$([int]$ts.TotalSeconds) s" }
            $p -join ' '
        }
        # a part that cannot be read is named in the log, the rest continues
        $try = { param([string]$What, [scriptblock]$Block) try { & $Block } catch { Write-Host "WARNING: $What not read: $($_.Exception.Message)" -ForegroundColor Yellow; $null } }
        $opt = { param($values, [int]$id) $o = @($values | Where-Object { [int]$_.OptionId -eq $id }) | Select-Object -First 1; if ($o) { (@($o.Value) | ForEach-Object { "$_" }) -join ', ' } else { '' } }
        $ipNum = { param($ip) $b = ([System.Net.IPAddress]::Parse("$ip")).GetAddressBytes(); [array]::Reverse($b); [double][BitConverter]::ToUInt32($b, 0) }

        $fqdn = try { [System.Net.Dns]::GetHostEntry("$env:COMPUTERNAME").HostName } catch { "$env:COMPUTERNAME" }
        $setting = & $try 'DHCP server settings' { Get-DhcpServerSetting -ErrorAction Stop }
        $inDc = @(& $try 'Authorized DHCP servers in Active Directory' { Get-DhcpServerInDC -ErrorAction Stop })
        $ver = & $try 'DHCP server version' { Get-DhcpServerVersion -ErrorAction Stop }
        $audit = & $try 'Audit log settings' { Get-DhcpServerAuditLog -ErrorAction Stop }
        $dns4 = & $try 'Dynamic DNS update settings' { Get-DhcpServerv4DnsSetting -ErrorAction Stop }
        $cred = & $try 'DNS registration account' { Get-DhcpServerDnsCredential -ErrorAction Stop }
        $srvOpt4 = @(& $try 'Server options (IPv4)' { Get-DhcpServerv4OptionValue -ErrorAction Stop })
        $srvOpt6 = @(& $try 'Server options (IPv6)' { Get-DhcpServerv6OptionValue -ErrorAction Stop })
        $fo = @(& $try 'Failover relationships' { Get-DhcpServerv4Failover -ErrorAction Stop })
        $scopes4 = @(Get-DhcpServerv4Scope -ErrorAction Stop)
        $stats4 = @(& $try 'Scope statistics (IPv4)' { Get-DhcpServerv4ScopeStatistics -ErrorAction Stop })
        $scopes6 = @(& $try 'Scopes (IPv6)' { Get-DhcpServerv6Scope -ErrorAction Stop })
        $stats6 = @(& $try 'Scope statistics (IPv6)' { Get-DhcpServerv6ScopeStatistics -ErrorAction Stop })

        # the effective value of an option: the scope's own value, otherwise the server option
        $eff = { param($scopeVals, $serverVals, [int]$id) $v = & $opt $scopeVals $id; if ($v) { $v } else { $s = & $opt $serverVals $id; if ($s) { "$s (server)" } else { '' } } }

        $scopeRows = [System.Collections.Generic.List[object]]::new()
        $resRows = [System.Collections.Generic.List[object]]::new()
        $exRows = [System.Collections.Generic.List[object]]::new()
        $i = 0
        foreach ($s in $scopes4) {
            $i++
            $id = "$($s.ScopeId)"
            Write-Host "Progress: DHCP scopes $i of $($scopes4.Count + $scopes6.Count) scopes ($id)"
            $st = @($stats4 | Where-Object { "$($_.ScopeId)" -eq $id }) | Select-Object -First 1
            $ex = @(& $try "Exclusions of scope $id" { Get-DhcpServerv4ExclusionRange -ScopeId $s.ScopeId -ErrorAction Stop })
            $rs = @(& $try "Reservations of scope $id" { Get-DhcpServerv4Reservation -ScopeId $s.ScopeId -ErrorAction Stop })
            $ov = @(& $try "Options of scope $id" { Get-DhcpServerv4OptionValue -ScopeId $s.ScopeId -ErrorAction Stop })
            $sd = & $try "Dynamic DNS settings of scope $id" { Get-DhcpServerv4DnsSetting -ScopeId $s.ScopeId -ErrorAction Stop }
            $size = try { (& $ipNum $s.EndRange) - (& $ipNum $s.StartRange) + 1 } catch { $null }
            foreach ($e in $ex) { $exRows.Add([pscustomobject]@{ Family = 'IPv4'; Scope = $id; StartRange = "$($e.StartRange)"; EndRange = "$($e.EndRange)" }) }
            foreach ($r in $rs) { $resRows.Add([pscustomobject]@{ Family = 'IPv4'; Scope = $id; IPAddress = "$($r.IPAddress)"; Name = "$($r.Name)"; ClientId = "$($r.ClientId)"; Type = "$($r.Type)"; Description = "$($r.Description)" }) }
            $scopeRows.Add([pscustomobject]@{
                    Family            = 'IPv4'
                    Scope             = $id
                    Name              = "$($s.Name)"
                    SubnetMask        = "$($s.SubnetMask)"
                    StartRange        = "$($s.StartRange)"
                    EndRange          = "$($s.EndRange)"
                    Addresses         = $size
                    LeaseDuration     = & $span $s.LeaseDuration
                    State             = "$($s.State)"
                    Type              = "$($s.Type)"
                    Superscope        = "$($s.SuperscopeName)"
                    Description       = "$($s.Description)"
                    Free              = $(if ($st) { [double]$st.Free } else { $null })
                    InUse             = $(if ($st) { [double]$st.InUse } else { $null })
                    Reserved          = $(if ($st) { [double]$st.Reserved } else { $null })
                    PercentInUse      = $(if ($st) { [math]::Round([double]$st.PercentageInUse, 1) } else { $null })
                    Exclusions        = (@($ex | ForEach-Object { "$($_.StartRange)-$($_.EndRange)" }) -join '; ')
                    ExclusionCount    = $ex.Count
                    ReservationCount  = $rs.Count
                    Router            = & $eff $ov $srvOpt4 3
                    DnsServers        = & $eff $ov $srvOpt4 6
                    DomainName        = & $eff $ov $srvOpt4 15
                    DnsDynamicUpdates = $(if ($sd) { "$($sd.DynamicUpdates)" } else { '' })
                    Failover          = (@($fo | Where-Object { @($_.ScopeId | ForEach-Object { "$_" }) -contains $id } | ForEach-Object { "$($_.Name)" }) -join '; ')
                })
        }
        foreach ($s in $scopes6) {
            $i++
            $id = "$($s.Prefix)"
            Write-Host "Progress: DHCP scopes $i of $($scopes4.Count + $scopes6.Count) scopes ($id)"
            $st = @($stats6 | Where-Object { "$($_.Prefix)" -eq $id }) | Select-Object -First 1
            $ex = @(& $try "Exclusions of scope $id" { Get-DhcpServerv6ExclusionRange -Prefix $s.Prefix -ErrorAction Stop })
            $rs = @(& $try "Reservations of scope $id" { Get-DhcpServerv6Reservation -Prefix $s.Prefix -ErrorAction Stop })
            $ov = @(& $try "Options of scope $id" { Get-DhcpServerv6OptionValue -Prefix $s.Prefix -ErrorAction Stop })
            foreach ($e in $ex) { $exRows.Add([pscustomobject]@{ Family = 'IPv6'; Scope = $id; StartRange = "$($e.StartRange)"; EndRange = "$($e.EndRange)" }) }
            foreach ($r in $rs) { $resRows.Add([pscustomobject]@{ Family = 'IPv6'; Scope = $id; IPAddress = "$($r.IPAddress)"; Name = "$($r.Name)"; ClientId = "$($r.ClientDuid)"; Type = "IAID $($r.Iaid)"; Description = "$($r.Description)" }) }
            $scopeRows.Add([pscustomobject]@{
                    Family            = 'IPv6'
                    Scope             = $id
                    Name              = "$($s.Name)"
                    SubnetMask        = '/64'
                    StartRange        = ''
                    EndRange          = ''
                    Addresses         = $null
                    LeaseDuration     = "preferred $(& $span $s.PreferredLifeTime) · valid $(& $span $s.ValidLifeTime)"
                    State             = "$($s.State)"
                    Type              = 'DHCPv6'
                    Superscope        = ''
                    Description       = "$($s.Description)"
                    Free              = $(if ($st) { [double]$st.AddressesFree } else { $null })
                    InUse             = $(if ($st) { [double]$st.AddressesInUse } else { $null })
                    Reserved          = $rs.Count
                    PercentInUse      = $(if ($st) { [math]::Round([double]$st.PercentageInUse, 1) } else { $null })
                    Exclusions        = (@($ex | ForEach-Object { "$($_.StartRange)-$($_.EndRange)" }) -join '; ')
                    ExclusionCount    = $ex.Count
                    ReservationCount  = $rs.Count
                    Router            = ''
                    DnsServers        = & $eff $ov $srvOpt6 23
                    DomainName        = & $eff $ov $srvOpt6 24
                    DnsDynamicUpdates = ''
                    Failover          = ''
                })
        }

        $foRows = @(foreach ($f in $fo) {
                [pscustomobject]@{
                    Name                  = "$($f.Name)"
                    PartnerServer         = "$($f.PartnerServer)"
                    Mode                  = "$($f.Mode)"
                    ServerRole            = "$($f.ServerRole)"
                    LoadBalancePercent    = $f.LoadBalancePercent
                    ReservePercent        = $f.ReservePercent
                    MaxClientLeadTime     = & $span $f.MaxClientLeadTime
                    StateSwitchInterval   = & $span $f.StateSwitchInterval
                    State                 = "$($f.State)"
                    AutoStateTransition   = [bool]$f.AutoStateTransition
                    MessageAuthentication = [bool]$f.EnableAuth
                    Scopes                = (@($f.ScopeId | ForEach-Object { "$_" }) -join '; ')
                }
            })

        $authorized = if ($setting -and $null -ne $setting.IsAuthorized) { [bool]$setting.IsAuthorized }
                      elseif ($inDc.Count) { [bool](@($inDc | Where-Object { "$($_.DnsName)" -ieq $fqdn -or "$($_.DnsName)" -ieq "$env:COMPUTERNAME" }).Count) }
                      else { $null }
        $account = if ($cred -and "$($cred.UserName)") { if ("$($cred.DomainName)") { "$($cred.DomainName)\$($cred.UserName)" } else { "$($cred.UserName)" } } else { '' }
        $info = [pscustomobject]@{
            ServerName                = $fqdn
            Version                   = $(if ($ver) { "$($ver.MajorVersion).$($ver.MinorVersion)" } else { '' })
            AuthorizedInAD            = $authorized
            AuthorizedServersInAD     = (@($inDc | ForEach-Object { "$($_.DnsName)" }) -join '; ')
            DomainJoined              = $(if ($setting) { [bool]$setting.IsDomainJoined } else { $null })
            ConflictDetectionAttempts = $(if ($setting) { $setting.ConflictDetectionAttempts } else { $null })
            AuditLogEnabled           = $(if ($audit) { [bool]$audit.Enable } else { $null })
            AuditLogPath              = $(if ($audit) { "$($audit.Path)" } else { '' })
            AuditLogMaxMB             = $(if ($audit) { $audit.MaxMBFileSize } else { $null })
            DnsDynamicUpdates         = $(if ($dns4) { "$($dns4.DynamicUpdates)" } else { '' })
            DnsDeleteOnLeaseExpiry    = $(if ($dns4) { [bool]$dns4.DeleteDnsRROnLeaseExpiry } else { $null })
            DnsUpdateOlderClients     = $(if ($dns4) { [bool]$dns4.UpdateDnsRRForOlderClients } else { $null })
            DnsDisablePtrUpdate       = $(if ($dns4) { [bool]$dns4.DisableDnsPtrRRUpdate } else { $null })
            DnsNameProtection         = $(if ($dns4) { [bool]$dns4.NameProtection } else { $null })
            DnsCredentialConfigured   = [bool]$account
            DnsCredentialAccount      = $account
            ServerRouter              = & $opt $srvOpt4 3
            ServerDnsServers          = & $opt $srvOpt4 6
            ServerDomainName          = & $opt $srvOpt4 15
            ScopesIPv4                = $scopes4.Count
            ScopesIPv6                = $scopes6.Count
            Reservations              = $resRows.Count
            FailoverRelationships     = $foRows.Count
        }
        [pscustomobject]@{ Name = "$env:COMPUTERNAME"; Info = $info; Scopes = @($scopeRows); Reservations = @($resRows); Exclusions = @($exRows); Failover = $foRows }
    }

    $keys = 'DhcpServers', 'DhcpScopes', 'DhcpReservations', 'DhcpExclusions', 'DhcpFailover'
    $sets = @{}; foreach ($k in $keys) { $sets[$k] = [System.Collections.Generic.List[object]]::new() }
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: DHCP servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Info -ComputerName $name)) { $sets.DhcpServers.Add($row) }
            foreach ($pair in @(@('Scopes', 'DhcpScopes'), @('Reservations', 'DhcpReservations'), @('Exclusions', 'DhcpExclusions'), @('Failover', 'DhcpFailover'))) {
                foreach ($row in (Get-OnPremRows -Items $r.($pair[0]) -ComputerName $name)) { $sets[$pair[1]].Add($row) }
            }
            Write-Host "  $($name): $(@($r.Scopes).Count) scopes · $(@($r.Reservations).Count) reservations · authorized in AD: $(Format-OnPremYesNo $r.Info.AuthorizedInAD)" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: DHCP on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($k in $keys) { Write-OnPremDataset -BaseName $k -Paths $Paths -Data $sets[$k] }
    $failed
}
