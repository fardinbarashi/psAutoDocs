function Get-AutodocModuleCatalog {
    <#
        Every PowerShell module Autodoc uses, with what it is used for, where
        it comes from and where it has to be installed:
          Install = Gallery  installed from the PowerShell Gallery (this computer)
                    Rsat     Remote Server Administration Tools (this computer)
                    Role     comes with a server role or product; Autodoc reads
                             it on that server (this computer or remoting)
        The Microsoft Graph and ImportExcel modules come from
        Settings.psd1 (RequiredModules), so the list follows the settings.
    #>
    [CmdletBinding()]
    param([hashtable]$Settings)

    $graphUse = @{
        'Microsoft.Graph.Authentication'               = 'Sign-in and every Microsoft Graph request'
        'Microsoft.Graph.Identity.DirectoryManagement' = 'Tenant, domains, licences, directory roles, devices'
        'Microsoft.Graph.Groups'                       = 'Groups, members and owners'
        'Microsoft.Graph.Users'                        = 'Users and their properties'
        'Microsoft.Graph.Applications'                 = 'App registrations and enterprise applications'
        'Microsoft.Graph.Identity.SignIns'             = 'Conditional Access, authentication methods, tenant policies'
        'Microsoft.Graph.Identity.Governance'          = 'Privileged Identity Management and access reviews'
        'Microsoft.Graph.Reports'                      = 'Sign-in activity and usage reports'
        'Microsoft.Graph.Beta.Reports'                 = 'Reports that only the beta endpoint has'
    }
    $req = @(if ($Settings -and $Settings.RequiredModules) { @($Settings.RequiredModules) } else { @('ImportExcel', 'Microsoft.Graph.Authentication') })
    $list = [System.Collections.Generic.List[object]]::new()
    $add = {
        param($Name, $Area, $UsedFor, $Install, $Source, $Location, $Capability = '', $Feature = '')
        $list.Add([pscustomobject]@{ Name = $Name; Area = $Area; UsedFor = $UsedFor; Install = $Install; Source = $Source; Location = $Location; Capability = $Capability; Feature = $Feature })
    }
    foreach ($m in @($req | Where-Object { $_ -like 'Microsoft.Graph*' } | Sort-Object { if ($_ -eq 'Microsoft.Graph.Authentication') { 0 } else { 1 } }, { $_ })) {
        & $add $m 'Entra ID' $(if ($graphUse[$m]) { $graphUse[$m] } else { 'Microsoft Graph' }) 'Gallery' 'PowerShell Gallery' 'This computer'
    }
    foreach ($m in @($req | Where-Object { $_ -notlike 'Microsoft.Graph*' })) {
        & $add $m 'Excel' $(if ($m -eq 'ImportExcel') { 'Excel files: raw data and the KPI workbooks' } else { 'Used by Autodoc' }) 'Gallery' 'PowerShell Gallery' 'This computer'
    }
    & $add 'ActiveDirectory' 'On-premises' 'Active Directory: forest, domains, sites, users, computers, groups, Group Policy links' 'Rsat' 'RSAT: Active Directory module' 'This computer' 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0' 'RSAT-AD-PowerShell'
    & $add 'DhcpServer' 'On-premises' 'DHCP: scopes, reservations, options, failover, settings' 'Role' 'DHCP Server role' 'The DHCP server'
    & $add 'DnsServer' 'On-premises' 'DNS: zones, forwarders, recursion, scavenging, DNSSEC' 'Role' 'DNS Server role' 'The DNS server'
    & $add 'ADFS' 'On-premises' 'AD FS: farm, trusts, certificates, endpoints' 'Role' 'AD FS role' 'The AD FS server'
    & $add 'WebApplicationProxy' 'On-premises' 'Web Application Proxy: published applications' 'Role' 'Remote Access role (WAP)' 'The WAP server'
    & $add 'WebAdministration' 'On-premises' 'IIS: site state and HTTPS certificates (the configuration file is read without it)' 'Role' 'IIS (Management Scripts and Tools)' 'The IIS server'
    & $add 'SharePointServer' 'On-premises' 'SharePoint Server: farm, web applications, sites (2016 and 2019: snap-in Microsoft.SharePoint.PowerShell)' 'Role' 'SharePoint Server' 'A SharePoint farm server'
    @($list)
}

function Get-AutodocModuleStatus {
    <# The catalog with the version installed on this computer (empty when not installed). #>
    [CmdletBinding()]
    param([hashtable]$Settings)
    foreach ($m in (Get-AutodocModuleCatalog -Settings $Settings)) {
        $v = @(Get-Module -ListAvailable -Name $m.Name -ErrorAction SilentlyContinue | Sort-Object Version -Descending | Select-Object -First 1)
        $m | Add-Member -NotePropertyName Installed -NotePropertyValue $(if ($v.Count) { "$($v[0].Version)" } else { '' }) -Force -PassThru
    }
}

function Install-AutodocModules {
    <#
        Installs the modules Autodoc needs on this computer that are missing:
        - PowerShell Gallery (Microsoft Graph, ImportExcel), for the current
          user. Every Graph module gets the same version: the one already
          loaded in this session, else the highest version installed within
          the limits in Settings.psd1, else the newest release within them.
        - RSAT Active Directory module: Windows capability on Windows 10/11,
          Windows feature on Windows Server. Needs an administrator.
        Modules that come with a server role (DHCP, DNS, AD FS, WAP, IIS,
        SharePoint) are not installed: Autodoc reads them on that server.
        Nothing that is installed already is changed.
    #>
    [CmdletBinding()]
    param([hashtable]$Settings)

    Write-Host "PowerShell modules    $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
    $isDesktop = $PSVersionTable.PSEdition -eq 'Desktop'
    $onWindows = $env:OS -eq 'Windows_NT'
    $isAdmin = $false
    if ($onWindows) { try { $isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator) } catch { $isAdmin = $false } }
    $cat = @(Get-AutodocModuleCatalog -Settings $Settings)
    $todo = @($cat | Where-Object { $_.Install -ne 'Role' })
    $done = 0; $present = 0; $skipped = 0; $failed = 0

    # the NuGet provider: without it Install-Module stops and asks
    if ($isDesktop) {
        try {
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [version]'2.8.5.201' })) {
                Write-Host "Installing the NuGet package provider (needed by Install-Module)..." -ForegroundColor Yellow
                Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop | Out-Null
            }
        }
        catch { Write-Host "WARNING: The NuGet package provider could not be installed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
    }

    # the Graph version every Graph module gets
    $graph = @($todo | Where-Object { $_.Name -like 'Microsoft.Graph*' } | ForEach-Object { $_.Name })
    $gv = $null
    if ($graph.Count) {
        $target = [version]$(if ($Settings.TargetGraphVersion) { $Settings.TargetGraphVersion } else { '2.33.0' })
        $cap = if ($isDesktop) { [version]$(if ($Settings.MaxGraphVersionDesktop) { $Settings.MaxGraphVersionDesktop } else { '2.33.0' }) } else { [version]$(if ($Settings.MaxGraphVersion) { $Settings.MaxGraphVersion } else { '99.0' }) }
        $loaded = @(Get-Module -Name Microsoft.Graph.Authentication | Sort-Object Version -Descending)
        $have = @(Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | ForEach-Object { $_.Version } | Where-Object { $_ -ge $target -and $_ -le $cap } | Sort-Object -Descending -Unique)
        if ($loaded.Count) { $gv = $loaded[0].Version; Write-Host "Microsoft Graph $gv is loaded in this session - the other Graph modules are installed in the same version." -ForegroundColor DarkGray }
        elseif ($have.Count) { $gv = $have[0]; Write-Host "Microsoft Graph $gv is installed - missing Graph modules are installed in the same version." -ForegroundColor DarkGray }
        else {
            try {
                $gv = @(Find-Module -Name Microsoft.Graph.Authentication -Repository PSGallery -AllVersions -ErrorAction Stop | ForEach-Object { try { [version]"$($_.Version)" } catch { $null } } | Where-Object { $_ -and $_ -ge $target -and $_ -le $cap } | Sort-Object -Descending)[0]
            }
            catch { Write-Host "WARNING: The PowerShell Gallery could not be read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
            if (-not $gv) { $gv = $target }
            Write-Host "Microsoft Graph is not installed - version $gv is installed (highest allowed in $(if ($isDesktop) { 'Windows PowerShell 5.1' } else { 'PowerShell 7' }): $cap)." -ForegroundColor DarkGray
        }
    }

    $i = 0
    foreach ($m in $todo) {
        $i++
        Write-Host "Progress: modules $i of $($todo.Count) modules ($($m.Name))"
        try {
            switch ($m.Install) {
                'Gallery' {
                    $inst = @(Get-Module -ListAvailable -Name $m.Name)
                    $want = if ($m.Name -like 'Microsoft.Graph*') { $gv } else { $null }
                    if (($want -and @($inst | Where-Object { $_.Version -eq $want }).Count) -or (-not $want -and $inst.Count)) {
                        $present++; Write-Host "  $($m.Name): installed ($(@($inst | Sort-Object Version -Descending)[0].Version))" -ForegroundColor DarkGray; break
                    }
                    $p = @{ Name = $m.Name; Repository = 'PSGallery'; Scope = 'CurrentUser'; Force = $true; AllowClobber = $true; ErrorAction = 'Stop' }
                    if ($want) { $p.RequiredVersion = $want }
                    Write-Host "  $($m.Name): installing$(if ($want) { " $want" }) from the PowerShell Gallery..." -ForegroundColor Yellow
                    Install-Module @p
                    $done++; Write-Host "  $($m.Name): installed" -ForegroundColor DarkGreen
                }
                'Rsat' {
                    if (Get-Module -ListAvailable -Name $m.Name) { $present++; Write-Host "  $($m.Name): installed" -ForegroundColor DarkGray; break }
                    if (-not $onWindows) { $skipped++; Write-Host "  $($m.Name): only on Windows - skipped" -ForegroundColor DarkGray; break }
                    $client = $true
                    try { $client = [int](Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop).ProductType -eq 1 } catch { $client = $true }
                    $how = if ($client) { "Add-WindowsCapability -Online -Name $($m.Capability)" } else { "Install-WindowsFeature -Name $($m.Feature)" }
                    if (-not $isAdmin) {
                        $skipped++
                        Write-Host "  $($m.Name): not installed - RSAT needs an administrator. Start PowerShell as administrator and run: $how" -ForegroundColor Yellow
                        break
                    }
                    Write-Host "  $($m.Name): installing ($how) - this can take a few minutes..." -ForegroundColor Yellow
                    if ($client) { Add-WindowsCapability -Online -Name $m.Capability -ErrorAction Stop | Out-Null }
                    else { Install-WindowsFeature -Name $m.Feature -ErrorAction Stop | Out-Null }
                    $done++; Write-Host "  $($m.Name): installed" -ForegroundColor DarkGreen
                }
            }
        }
        catch { $failed++; Write-Host "ERROR: $($m.Name) could not be installed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($m in @($cat | Where-Object { $_.Install -eq 'Role' })) {
        Write-Host "  $($m.Name): comes with $($m.Source) - read on $($m.Location.Substring(0, 1).ToLower() + $m.Location.Substring(1)), nothing to install here" -ForegroundColor DarkGray
    }
    Write-Host ""
    Write-Host "Done. Installed: $done · already installed: $present · skipped: $skipped · failed: $failed" -ForegroundColor $(if ($failed) { 'Yellow' } else { 'Green' })
    if ($done) { Write-Host "Modules installed now are used from the next run (a new PowerShell session for Microsoft Graph)." -ForegroundColor DarkGray }
}
