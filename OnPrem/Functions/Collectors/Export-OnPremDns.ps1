function Export-OnPremDns {
    <#
        DNS: reads the DNS Server role on each DNS server (this computer or
        through PowerShell remoting) with the DnsServer module. Read-only:
        only Get-DnsServer* cmdlets.
        Datasets (ComputerName first):
          DnsServers     version, listening addresses, recursion, forwarders,
                         aging and scavenging, DNSSEC validation, the global
                         query block list
          DnsZones       primary, secondary and stub zones with type, AD
                         integration, replication scope, dynamic updates,
                         DNSSEC signing and aging (zones that Windows creates
                         itself are left out)
          DnsForwarders  the server forwarders and every conditional forwarder
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        if (-not (Get-Command -Name Get-DnsServerZone -ErrorAction SilentlyContinue)) {
            try { Import-Module DnsServer -ErrorAction Stop }
            catch { throw "The DnsServer module is not on this server - the DNS Server role or its management tools are not installed here." }
        }
        $span = {
            param($t)
            if ($null -eq $t -or "$t" -eq '') { return '' }
            try { $ts = [timespan]$t } catch { return "$t" }
            $p = @(); if ($ts.Days) { $p += "$($ts.Days) d" }; if ($ts.Hours) { $p += "$($ts.Hours) h" }; if ($ts.Minutes) { $p += "$($ts.Minutes) min" }
            if (-not $p) { $p += "$([int]$ts.TotalSeconds) s" }
            $p -join ' '
        }
        $try = { param([string]$What, [scriptblock]$Block) try { & $Block } catch { Write-Host "WARNING: $What not read: $($_.Exception.Message)" -ForegroundColor Yellow; $null } }
        $ips = { param($v) (@($v) | Where-Object { $null -ne $_ } | ForEach-Object { "$($_.IPAddressToString)" -replace '^$', "$_" }) -join ', ' }

        $fqdn = try { [System.Net.Dns]::GetHostEntry("$env:COMPUTERNAME").HostName } catch { "$env:COMPUTERNAME" }
        $set = & $try 'DNS server settings' { Get-DnsServerSetting -All -ErrorAction Stop }
        $rec = & $try 'Recursion settings' { Get-DnsServerRecursion -ErrorAction Stop }
        $fwd = & $try 'Forwarders' { Get-DnsServerForwarder -ErrorAction Stop }
        $scv = & $try 'Aging and scavenging' { Get-DnsServerScavenging -ErrorAction Stop }
        $gqb = & $try 'Global query block list' { Get-DnsServerGlobalQueryBlockList -ErrorAction Stop }
        $all = @(Get-DnsServerZone -ErrorAction Stop | Where-Object { -not $_.IsAutoCreated -and "$($_.ZoneName)" -ne 'TrustAnchors' })
        $zones = @($all | Where-Object { "$($_.ZoneType)" -ne 'Forwarder' })
        $cfw = @($all | Where-Object { "$($_.ZoneType)" -eq 'Forwarder' })

        $zoneRows = [System.Collections.Generic.List[object]]::new()
        $i = 0
        foreach ($z in $zones) {
            $i++
            Write-Host "Progress: DNS zones $i of $($zones.Count) zones ($($z.ZoneName))"
            $ag = $null
            if ("$($z.ZoneType)" -eq 'Primary') { $ag = & $try "Aging of zone $($z.ZoneName)" { Get-DnsServerZoneAging -Name $z.ZoneName -ErrorAction Stop } }
            $zoneRows.Add([pscustomobject]@{
                    Zone              = "$($z.ZoneName)"
                    ZoneType          = "$($z.ZoneType)"
                    Lookup            = $(if ($z.IsReverseLookupZone) { 'Reverse' } else { 'Forward' })
                    AdIntegrated      = [bool]$z.IsDsIntegrated
                    ReplicationScope  = $(if ($z.IsDsIntegrated) { "$($z.ReplicationScope)" } else { '' })
                    DirectoryPartition = "$($z.DirectoryPartitionName)"
                    DynamicUpdate     = "$($z.DynamicUpdate)"
                    Signed            = [bool]$z.IsSigned
                    AgingEnabled      = $(if ($ag) { [bool]$ag.AgingEnabled } else { $null })
                    RefreshInterval   = $(if ($ag) { & $span $ag.RefreshInterval } else { '' })
                    NoRefreshInterval = $(if ($ag) { & $span $ag.NoRefreshInterval } else { '' })
                    ScavengeServers   = $(if ($ag) { & $ips $ag.ScavengeServers } else { '' })
                    MasterServers     = & $ips $z.MasterServers
                    ZoneFile          = "$($z.ZoneFile)"
                    Paused            = [bool]$z.IsPaused
                })
        }

        $fwdRows = [System.Collections.Generic.List[object]]::new()
        if ($fwd -and @($fwd.IPAddress).Count) {
            $fwdRows.Add([pscustomobject]@{ Type = 'Server'; Zone = ''; Addresses = (& $ips $fwd.IPAddress); TimeoutSeconds = $fwd.Timeout; UseRootHints = [bool]$fwd.UseRootHint; AdIntegrated = $null; ReplicationScope = '' })
        }
        foreach ($c in $cfw) {
            $fwdRows.Add([pscustomobject]@{ Type = 'Conditional'; Zone = "$($c.ZoneName)"; Addresses = (& $ips $c.MasterServers); TimeoutSeconds = $c.ForwarderTimeout; UseRootHints = $null; AdIntegrated = [bool]$c.IsDsIntegrated; ReplicationScope = $(if ($c.IsDsIntegrated) { "$($c.ReplicationScope)" } else { '' }) })
        }

        $info = [pscustomobject]@{
            ServerName              = $fqdn
            Version                 = $(if ($set) { "$($set.MajorVersion).$($set.MinorVersion).$($set.BuildNumber)" } else { '' })
            ListeningAddresses      = $(if ($set) { & $ips $set.ListeningIPAddress } else { '' })
            RecursionEnabled        = $(if ($rec) { [bool]$rec.Enable } else { $null })
            RecursionTimeoutSeconds = $(if ($rec) { $rec.Timeout } else { $null })
            SecureResponses         = $(if ($rec) { [bool]$rec.SecureResponse } else { $null })
            Forwarders              = $(if ($fwd) { & $ips $fwd.IPAddress } else { '' })
            ForwarderTimeoutSeconds = $(if ($fwd) { $fwd.Timeout } else { $null })
            UseRootHints            = $(if ($fwd) { [bool]$fwd.UseRootHint } else { $null })
            ConditionalForwarders   = $cfw.Count
            ScavengingEnabled       = $(if ($scv) { [bool]$scv.ScavengingState } else { $null })
            ScavengingInterval      = $(if ($scv) { & $span $scv.ScavengingInterval } else { '' })
            DefaultRefreshInterval  = $(if ($scv) { & $span $scv.RefreshInterval } else { '' })
            DefaultNoRefreshInterval = $(if ($scv) { & $span $scv.NoRefreshInterval } else { '' })
            LastScavenge            = $(if ($scv -and $scv.LastScavengeTime) { try { ([datetime]$scv.LastScavengeTime).ToString('yyyy-MM-dd HH:mm') } catch { "$($scv.LastScavengeTime)" } } else { '' })
            DnsSecValidation        = $(if ($set -and $null -ne $set.EnableDnsSec) { [bool]$set.EnableDnsSec } else { $null })
            SignedZones             = @($zones | Where-Object { $_.IsSigned }).Count
            BlockListEnabled        = $(if ($gqb) { [bool]$gqb.Enable } else { $null })
            BlockList               = $(if ($gqb) { (@($gqb.List) -join ', ') } else { '' })
            Zones                   = $zones.Count
        }
        [pscustomobject]@{ Name = "$env:COMPUTERNAME"; Info = $info; Zones = @($zoneRows); Forwarders = @($fwdRows) }
    }

    $keys = 'DnsServers', 'DnsZones', 'DnsForwarders'
    $sets = @{}; foreach ($k in $keys) { $sets[$k] = [System.Collections.Generic.List[object]]::new() }
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: DNS servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Info -ComputerName $name)) { $sets.DnsServers.Add($row) }
            foreach ($row in (Get-OnPremRows -Items $r.Zones -ComputerName $name)) { $sets.DnsZones.Add($row) }
            foreach ($row in (Get-OnPremRows -Items $r.Forwarders -ComputerName $name)) { $sets.DnsForwarders.Add($row) }
            Write-Host "  $($name): $(@($r.Zones).Count) zones · $(@($r.Forwarders | Where-Object { $_.Type -eq 'Conditional' }).Count) conditional forwarders" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: DNS on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($k in $keys) { Write-OnPremDataset -BaseName $k -Paths $Paths -Data $sets[$k] }
    $failed
}
