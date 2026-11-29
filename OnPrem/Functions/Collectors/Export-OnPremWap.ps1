function Export-OnPremWap {
    <#
        Web Application Proxy (WAP): reads the proxy configuration and the
        published applications on each WAP server (this computer or through
        PowerShell remoting) with the WebApplicationProxy module that comes with
        the role. Read-only: only Get-WebApplicationProxy* cmdlets.
        Datasets (ComputerName first):
          WapServers       AD FS address, connected servers, version
          WapApplications  published applications with URLs, pre-authentication
                           and the external certificate
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        if (-not (Get-Command -Name Get-WebApplicationProxyConfiguration -ErrorAction SilentlyContinue)) {
            try { Import-Module WebApplicationProxy -ErrorAction Stop } catch { throw "The WebApplicationProxy module is not on this server - the Web Application Proxy role is not installed here." }
        }
        $d = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm') } else { '' } }
        $cfg = Get-WebApplicationProxyConfiguration -ErrorAction Stop
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction SilentlyContinue
        $cert = { param($thumb)
            if (-not "$thumb") { return $null }
            Get-Item -Path "Cert:\LocalMachine\My\$thumb" -ErrorAction SilentlyContinue
        }
        $server = [pscustomobject]@{
            AdfsUrl                  = "$($cfg.ADFSUrl)"
            ConnectedServers         = (@($cfg.ConnectedServersName) -join '; ')
            ConfigurationVersion     = "$($cfg.ConfigurationVersion)"
            OAuthAuthenticationUrl   = "$($cfg.OAuthAuthenticationURL)"
            PollingIntervalSeconds   = $cfg.ConfigurationChangesPollingIntervalSec
            OperatingSystem          = "$($os.Caption)"
        }
        $apps = @(Get-WebApplicationProxyApplication -ErrorAction Stop | ForEach-Object {
                $c = & $cert $_.ExternalCertificateThumbprint
                [pscustomobject]@{
                    Name                      = "$($_.Name)"
                    ExternalUrl               = "$($_.ExternalUrl)"
                    BackendServerUrl          = "$($_.BackendServerUrl)"
                    PreAuthentication         = "$($_.ExternalPreauthentication)"
                    AdfsRelyingParty          = "$($_.ADFSRelyingPartyName)"
                    BackendAuthenticationSpn  = "$($_.BackendServerAuthenticationSPN)"
                    HttpRedirect              = [bool]$_.EnableHTTPRedirect
                    OAuthAuthentication       = [bool]$_.UseOAuthAuthentication
                    TranslateUrlInRequestHeaders = -not [bool]$_.DisableTranslateUrlInRequestHeaders
                    BackendCertificateValidation = "$($_.BackendServerCertificateValidation)"
                    CertificateThumbprint     = "$($_.ExternalCertificateThumbprint)"
                    CertificateSubject        = "$($c.Subject)"
                    CertificateNotAfter       = & $d $c.NotAfter
                }
            })
        [pscustomobject]@{ Name = "$env:COMPUTERNAME"; Server = $server; Applications = $apps }
    }

    $srv = [System.Collections.Generic.List[object]]::new(); $app = [System.Collections.Generic.List[object]]::new()
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: WAP servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Server -ComputerName $name)) { $srv.Add($row) }
            foreach ($row in (Get-OnPremRows -Items $r.Applications -ComputerName $name)) { $app.Add($row) }
            Write-Host "  $($name): AD FS $("$($r.Server.AdfsUrl)") · $(@($r.Applications).Count) published applications" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: WAP on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    Write-OnPremDataset -BaseName 'WapServers' -Paths $Paths -Data $srv
    Write-OnPremDataset -BaseName 'WapApplications' -Paths $Paths -Data $app
    $failed
}
