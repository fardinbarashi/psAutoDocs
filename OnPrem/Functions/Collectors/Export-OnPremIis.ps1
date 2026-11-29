function Export-OnPremIis {
    <#
        IIS: reads the web server configuration on each server (this computer
        or through PowerShell remoting). The sites, bindings, applications and
        application pools come from applicationHost.config, so no module is
        needed; the state of the sites and the certificates on the HTTPS
        bindings are added when the WebAdministration module is there.
        Read-only. Passwords in the configuration are never read.
        Datasets (ComputerName first):
          IisServers       IIS version and the number of sites and pools
          IisSites         sites with state, physical path and log folder
          IisBindings      bindings, with the certificate for HTTPS
          IisApplications  applications and virtual directories
          IisAppPools      application pools
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        $cfgPath = Join-Path $env:windir 'System32\inetsrv\config\applicationHost.config'
        if (-not (Test-Path -LiteralPath $cfgPath)) { throw "IIS is not installed on this server (applicationHost.config was not found)." }
        [xml]$cfg = Get-Content -LiteralPath $cfgPath -Raw -ErrorAction Stop
        $ah = $cfg.configuration.'system.applicationHost'
        $ver = "$((Get-ItemProperty -Path 'HKLM:\SOFTWARE\Microsoft\InetStp' -ErrorAction SilentlyContinue).VersionString)"
        $d = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm') } else { '' } }

        # state and HTTPS certificates through WebAdministration when it is there
        $state = @{}; $certs = @{}
        if (Get-Module -ListAvailable -Name WebAdministration) {
            try {
                Import-Module WebAdministration -ErrorAction Stop
                foreach ($w in @(Get-Website -ErrorAction Stop)) { $state["$($w.name)"] = "$($w.state)" }
                foreach ($b in @(Get-ChildItem -Path 'IIS:\SslBindings' -ErrorAction Stop)) {
                    $thumb = "$($b.Thumbprint)"; $store = if ($b.Store) { "$($b.Store)" } else { 'My' }
                    $c = Get-Item -Path "Cert:\LocalMachine\$store\$thumb" -ErrorAction SilentlyContinue
                    $key = "$(if ($b.Host) { $b.Host } else { '' }):$($b.Port)"
                    $certs[$key] = [pscustomobject]@{ Thumbprint = $thumb; Subject = "$($c.Subject)"; NotAfter = & $d $c.NotAfter; Store = $store }
                    if (-not $certs.ContainsKey(":$($b.Port)")) { $certs[":$($b.Port)"] = $certs[$key] }
                }
            }
            catch { Write-Host "WARNING: Site state and HTTPS certificates not read (WebAdministration): $($_.Exception.Message)" -ForegroundColor Yellow }
        }

        $siteDefLog = "$($ah.sites.siteDefaults.logFile.directory)"
        $sites = [System.Collections.Generic.List[object]]::new(); $bindings = [System.Collections.Generic.List[object]]::new(); $apps = [System.Collections.Generic.List[object]]::new()
        foreach ($s in @($ah.sites.site)) {
            if (-not $s) { continue }
            $rootApp = @($s.application | Where-Object { $_.path -eq '/' }) | Select-Object -First 1
            $rootDir = @($rootApp.virtualDirectory | Where-Object { $_.path -eq '/' }) | Select-Object -First 1
            $log = if ($s.logFile -and $s.logFile.directory) { "$($s.logFile.directory)" } else { $siteDefLog }
            $sites.Add([pscustomobject]@{
                    Site            = "$($s.name)"; Id = [int]$s.id
                    State           = $(if ($state.ContainsKey("$($s.name)")) { $state["$($s.name)"] } else { '' })
                    AutoStart       = $(if ("$($s.serverAutoStart)") { "$($s.serverAutoStart)" } else { 'true' })
                    ApplicationPool = $(if ($rootApp.applicationPool) { "$($rootApp.applicationPool)" } else { "$($ah.sites.applicationDefaults.applicationPool)" })
                    PhysicalPath    = "$($rootDir.physicalPath)"
                    Bindings        = (@($s.bindings.binding | ForEach-Object { "$($_.protocol) $($_.bindingInformation)" }) -join '; ')
                    LogFolder       = $log
                })
            foreach ($b in @($s.bindings.binding)) {
                if (-not $b) { continue }
                $parts = "$($b.bindingInformation)" -split ':', 3
                $hostName = if ($parts.Count -ge 3) { $parts[2] } else { '' }
                $port = if ($parts.Count -ge 2) { $parts[1] } else { '' }
                $cert = $null
                if ("$($b.protocol)" -eq 'https') { $cert = if ($certs.ContainsKey("$($hostName):$port")) { $certs["$($hostName):$port"] } elseif ($certs.ContainsKey(":$port")) { $certs[":$port"] } }
                $bindings.Add([pscustomobject]@{
                        Site = "$($s.name)"; Protocol = "$($b.protocol)"; IPAddress = $(if ($parts.Count) { $parts[0] } else { '' }); Port = $port; HostName = $hostName
                        SslFlags = "$($b.sslFlags)"; CertificateSubject = "$($cert.Subject)"; CertificateThumbprint = "$($cert.Thumbprint)"; CertificateNotAfter = "$($cert.NotAfter)"
                    })
            }
            foreach ($a in @($s.application)) {
                if (-not $a) { continue }
                foreach ($v in @($a.virtualDirectory)) {
                    if (-not $v) { continue }
                    $apps.Add([pscustomobject]@{
                            Site = "$($s.name)"; Application = "$($a.path)"; VirtualDirectory = "$($v.path)"; PhysicalPath = "$($v.physicalPath)"
                            ApplicationPool = $(if ($a.applicationPool) { "$($a.applicationPool)" } else { "$($ah.sites.applicationDefaults.applicationPool)" })
                        })
                }
            }
        }
        $def = $ah.applicationPools.applicationPoolDefaults
        $pools = @(foreach ($p in @($ah.applicationPools.add)) {
                if (-not $p) { continue }
                $pick = { param($a, $b, $c) if ("$a") { "$a" } elseif ("$b") { "$b" } else { $c } }
                [pscustomobject]@{
                    ApplicationPool  = "$($p.name)"
                    RuntimeVersion   = & $pick $p.managedRuntimeVersion $def.managedRuntimeVersion 'v4.0'
                    PipelineMode     = & $pick $p.managedPipelineMode $def.managedPipelineMode 'Integrated'
                    Identity         = & $pick $p.processModel.identityType $def.processModel.identityType 'ApplicationPoolIdentity'
                    UserName         = "$($p.processModel.userName)"
                    StartMode        = & $pick $p.startMode $def.startMode 'OnDemand'
                    AutoStart        = & $pick $p.autoStart $def.autoStart 'true'
                    Enable32Bit      = & $pick $p.enable32BitAppOnWin64 $def.enable32BitAppOnWin64 'false'
                    IdleTimeout      = & $pick $p.processModel.idleTimeout $def.processModel.idleTimeout '00:20:00'
                    RecycleInterval  = & $pick $p.recycling.periodicRestart.time $def.recycling.periodicRestart.time '1.05:00:00'
                    Sites            = (@($apps | Where-Object { $_.ApplicationPool -eq "$($p.name)" } | ForEach-Object { $_.Site } | Select-Object -Unique) -join '; ')
                }
            })
        [pscustomobject]@{
            Name = "$env:COMPUTERNAME"
            Server = [pscustomobject]@{ IisVersion = $ver; Sites = $sites.Count; ApplicationPools = $pools.Count; Applications = @($apps | Where-Object { $_.VirtualDirectory -eq '/' }).Count; DefaultLogFolder = $siteDefLog; StateRead = [bool]$state.Count }
            Sites = @($sites); Bindings = @($bindings); Applications = @($apps); Pools = $pools
        }
    }

    $sets = @{ IisServers = [System.Collections.Generic.List[object]]::new(); IisSites = [System.Collections.Generic.List[object]]::new(); IisBindings = [System.Collections.Generic.List[object]]::new()
        IisApplications = [System.Collections.Generic.List[object]]::new(); IisAppPools = [System.Collections.Generic.List[object]]::new() }
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: IIS servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Server -ComputerName $name)) { $sets.IisServers.Add($row) }
            foreach ($pair in @(@('Sites', 'IisSites'), @('Bindings', 'IisBindings'), @('Applications', 'IisApplications'), @('Pools', 'IisAppPools'))) {
                foreach ($row in (Get-OnPremRows -Items $r.($pair[0]) -ComputerName $name)) { $sets[$pair[1]].Add($row) }
            }
            Write-Host "  $($name): IIS $("$($r.Server.IisVersion)") · $(@($r.Sites).Count) sites · $(@($r.Pools).Count) application pools" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: IIS on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($k in 'IisServers', 'IisSites', 'IisBindings', 'IisApplications', 'IisAppPools') {
        Write-OnPremDataset -BaseName $k -Paths $Paths -Data $sets[$k]
    }
    $failed
}
