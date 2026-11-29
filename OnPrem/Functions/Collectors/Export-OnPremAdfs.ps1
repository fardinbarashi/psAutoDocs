function Export-OnPremAdfs {
    <#
        AD FS: reads the federation service on each AD FS server (this
        computer or through PowerShell remoting) with the ADFS module that is
        installed with the role. Read-only: only Get-Adfs* cmdlets.
        Datasets (ComputerName first):
          AdfsFarm             federation service name, identifier, farm level,
                               service account, ports and the main properties
          AdfsNodes            the servers in the farm
          AdfsRelyingParties   relying party trusts
          AdfsClaimsProviders  claims provider trusts
          AdfsCertificates     token-signing, token-decryption and service
                               communication certificates
          AdfsEndpoints        enabled endpoints
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        if (-not (Get-Command -Name Get-AdfsProperties -ErrorAction SilentlyContinue)) {
            try { Import-Module ADFS -ErrorAction Stop } catch { throw "The ADFS module is not on this server - the AD FS role is not installed here." }
        }
        $d = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm') } else { '' } }
        $p = Get-AdfsProperties -ErrorAction Stop
        $farm = $null; try { $farm = Get-AdfsFarmInformation -ErrorAction Stop } catch { Write-Host "WARNING: Farm information not read (Get-AdfsFarmInformation needs AD FS 2016 or later): $($_.Exception.Message)" -ForegroundColor Yellow }
        $svc = Get-CimInstance -ClassName Win32_Service -Filter "Name='adfssrv'" -ErrorAction SilentlyContinue
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
        $ssl = @(); try { $ssl = @(Get-AdfsSslCertificate -ErrorAction Stop) } catch { Write-Host "WARNING: SSL certificate binding not read: $($_.Exception.Message)" -ForegroundColor Yellow }
        $info = [pscustomobject]@{
            FederationServiceName      = "$($p.HostName)"
            DisplayName                = "$($p.DisplayName)"
            Identifier                 = "$($p.Identifier)"
            FarmBehaviorLevel          = $(if ($farm) { "$($farm.CurrentFarmBehavior)" } else { '' })
            ServiceAccount             = "$($svc.StartName)"
            ServiceState               = "$($svc.State)"
            OperatingSystem            = "$($os.Caption)"
            HttpsPort                  = $p.HttpsPort
            HttpPort                   = $p.HttpPort
            SslCertificateHash         = (@($ssl | ForEach-Object { "$($_.CertificateHash)" } | Select-Object -Unique) -join '; ')
            AutoCertificateRollover    = [bool]$p.AutoCertificateRollover
            CertificateDuration        = $p.CertificateDuration
            ExtranetLockoutEnabled     = [bool]$p.ExtranetLockoutEnabled
            ExtranetLockoutThreshold   = $p.ExtranetLockoutThreshold
            ExtranetObservationWindow  = "$($p.ExtranetObservationWindow)"
            IdpInitiatedSignonPage     = [bool]$p.EnableIdPInitiatedSignonPage
            AuditLevel                 = "$($p.AuditLevel)"
            LogLevel                   = (@($p.LogLevel) -join '; ')
            SsoLifetimeMinutes         = $p.SsoLifetime
            PersistentSsoEnabled       = [bool]$p.EnablePersistentSso
        }
        $nodes = @()
        if ($farm) { $nodes = @($farm.FarmNodes | ForEach-Object { [pscustomobject]@{ Server = "$($_.FQDN)"; BehaviorLevel = "$($_.BehaviorLevel)"; LastHeartbeat = & $d $_.HeartbeatTmeStamp } }) }
        $rps = @(Get-AdfsRelyingPartyTrust -ErrorAction Stop | ForEach-Object {
                $rules = "$($_.IssuanceTransformRules)"
                [pscustomobject]@{
                    Name                    = "$($_.Name)"
                    Identifier              = (@($_.Identifier) -join '; ')
                    Enabled                 = [bool]$_.Enabled
                    AccessControlPolicy     = "$($_.AccessControlPolicyName)"
                    WsFedEndpoint           = "$($_.WSFedEndpoint)"
                    SamlEndpoints           = @($_.SamlEndpoints).Count
                    MetadataUrl             = "$($_.MetadataUrl)"
                    MonitoringEnabled       = [bool]$_.MonitoringEnabled
                    AutoUpdateEnabled       = [bool]$_.AutoUpdateEnabled
                    IssuanceTransformRules  = ([regex]::Matches($rules, '=>')).Count
                    SignatureAlgorithm      = "$($_.SignatureAlgorithm)"
                    EncryptClaims           = [bool]$_.EncryptClaims
                    TokenLifetimeMinutes    = $_.TokenLifetime
                    EncryptionCertificateNotAfter = $(if ($_.EncryptionCertificate) { & $d $_.EncryptionCertificate.NotAfter } else { '' })
                    Notes                   = "$($_.Notes)"
                }
            })
        $cps = @(Get-AdfsClaimsProviderTrust -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ Name = "$($_.Name)"; Identifier = "$($_.Identifier)"; Enabled = [bool]$_.Enabled; MetadataUrl = "$($_.MetadataUrl)"; AutoUpdateEnabled = [bool]$_.AutoUpdateEnabled }
            })
        $certs = @(Get-AdfsCertificate -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ CertificateType = "$($_.CertificateType)"; IsPrimary = [bool]$_.IsPrimary; Subject = "$($_.Certificate.Subject)"; Thumbprint = "$($_.Thumbprint)"
                    NotBefore = & $d $_.Certificate.NotBefore; NotAfter = & $d $_.Certificate.NotAfter }
            })
        $eps = @(Get-AdfsEndpoint -ErrorAction SilentlyContinue | Where-Object { $_.Enabled } | ForEach-Object {
                [pscustomobject]@{ AddressPath = "$($_.AddressPath)"; Protocol = "$($_.Protocol)"; Proxy = [bool]$_.Proxy; SecurityMode = "$($_.SecurityMode)" }
            })
        [pscustomobject]@{ Name = "$env:COMPUTERNAME"; Info = $info; Nodes = $nodes; RelyingParties = $rps; ClaimsProviders = $cps; Certificates = $certs; Endpoints = $eps }
    }

    $sets = @{ AdfsFarm = [System.Collections.Generic.List[object]]::new(); AdfsNodes = [System.Collections.Generic.List[object]]::new(); AdfsRelyingParties = [System.Collections.Generic.List[object]]::new()
        AdfsClaimsProviders = [System.Collections.Generic.List[object]]::new(); AdfsCertificates = [System.Collections.Generic.List[object]]::new(); AdfsEndpoints = [System.Collections.Generic.List[object]]::new() }
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: AD FS servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Info -ComputerName $name)) { $sets.AdfsFarm.Add($row) }
            foreach ($pair in @(@('Nodes', 'AdfsNodes'), @('RelyingParties', 'AdfsRelyingParties'), @('ClaimsProviders', 'AdfsClaimsProviders'), @('Certificates', 'AdfsCertificates'), @('Endpoints', 'AdfsEndpoints'))) {
                foreach ($row in (Get-OnPremRows -Items $r.($pair[0]) -ComputerName $name)) { $sets[$pair[1]].Add($row) }
            }
            Write-Host "  $($name): $("$($r.Info.FederationServiceName)") · $(@($r.RelyingParties).Count) relying party trusts" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: AD FS on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($k in 'AdfsFarm', 'AdfsNodes', 'AdfsRelyingParties', 'AdfsClaimsProviders', 'AdfsCertificates', 'AdfsEndpoints') {
        Write-OnPremDataset -BaseName $k -Paths $Paths -Data $sets[$k]
    }
    $failed
}
