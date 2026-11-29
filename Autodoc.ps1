<#
    Autodoc
    ------------------------------------------------------------------
    Documents a Microsoft Entra ID tenant with read-only Microsoft Graph
    calls: step 1 collects the data (JSON, CSV, Excel), step 2 builds the
    reports (Excel, SVG maps + PDF, HTML, Word system documentation).
    On-premises: Active Directory, Windows servers, DHCP, DNS, AD FS, IIS,
    Web Application Proxy and SharePoint Server are read with read-only
    cmdlets; their documents are built under Generate documents.

    Run modes:
      .\Autodoc.ps1                        # shows the GUI ( collect / Report)
      .\Autodoc.ps1 -All                   # collect every section, no GUI
      .\Autodoc.ps1 -Collectors UserInformation,ConditionalAccess    # collect only these datasets
      .\Autodoc.ps1 -All -Formats Excel    # collect everything, Excel output only
      .\Autodoc.ps1 -Mode Report           # step 2: build Excel charts from latest export
      .\Autodoc.ps1 -Mode UpdatePowerShell # install or update PowerShell 7 with winget
      .\Autodoc.ps1 -Mode InstallModules   # install the PowerShell modules Autodoc needs that are missing
      .\Autodoc.ps1 -WindowsPowerShell     # stay in Windows PowerShell 5.1 (Graph 2.33.0 only)
      .\Autodoc.ps1 -OnPrem AD,Server,Dhcp,Dns -Servers srv1,srv2 -DhcpServers dhcp1 -DnsServers dc1,dc2
                                           # on-premises: collect only, as for Entra ID
      .\Autodoc.ps1 -Mode Report -SourceFolder <export> -Documents Excel,Svg,Html,Word
                                           # build documents from an Entra ID or on-premises export

    Started in Windows PowerShell 5.1, Autodoc starts itself again in
    PowerShell 7 with the same parameters (and offers to install it with
    winget when it is missing). Microsoft Graph 2.34 and later do not work
    in Windows PowerShell 5.1.

    Author : Fardin Barashi
    Requires -Version 7.4
#>

param(
    [ValidateSet('Collect','Report','UpdatePowerShell','InstallModules')][string]$Mode,   # bypass the GUI
    [string[]]$Collectors,   # collect only these registry keys
    [string[]]$Formats,      # any of: Csv, Json, Excel (default: all three)
    [switch]$All,            # collect everything without the GUI
    [switch]$NoGui,          # headless full collect (same as -All)
    [switch]$WindowsPowerShell,  # stay in Windows PowerShell 5.1 instead of restarting in PowerShell 7
    [ValidateSet('AD','Server','Dhcp','Dns','Adfs','Iis','Wap','SharePoint')][string[]]$OnPrem,   # on-premises parts to collect, no GUI
    [string]$AdServer,           # on-premises: domain or domain controller (empty = this computer's domain)
    [string[]]$Servers,          # on-premises: Windows servers (empty = this computer)
    [string[]]$AdfsServers,      # on-premises: AD FS servers (empty = this computer)
    [string[]]$IisServers,       # on-premises: IIS servers (empty = this computer)
    [string[]]$DhcpServers,      # on-premises: DHCP servers (empty = this computer)
    [string[]]$DnsServers,       # on-premises: DNS servers (empty = this computer)
    [string[]]$WapServers,       # on-premises: Web Application Proxy servers (empty = this computer)
    [string]$SharePointServer,   # on-premises: a server in the SharePoint farm (empty = this computer)
    [ValidateSet('AD','Servers','SharePoint')][string[]]$Areas,   # -Mode Report on an on-premises export: areas (default: all with data)
    [ValidateSet('sv','en')][string]$WordLanguage = 'sv',   # -Mode Report: Word documentation language
    [string]$SourceFolder,       # -Mode Report: the export folder (Entra ID or on-premises; empty = latest Entra ID export)
    [ValidateSet('Excel','Svg','Html','Word')][string[]]$Documents   # -Mode Report: documents to build (default Excel)
)

$ErrorActionPreference = 'Continue'
$ScriptRoot = $PSScriptRoot
$EntraRoot  = Join-Path $ScriptRoot 'Entra'
$OnPremRoot = Join-Path $ScriptRoot 'OnPrem'
$ExportsRoot = Join-Path $EntraRoot 'files\exports'

# --- Execution policy: Bypass for this PowerShell session only -------------
# Scope Process changes nothing on the computer: it ends when this window closes.
if ($env:OS -eq 'Windows_NT') {
    try { Set-ExecutionPolicy -ExecutionPolicy Bypass -Scope Process -Force -ErrorAction Stop }
    catch { Write-Host "The execution policy could not be set to Bypass for this session: $($_.Exception.Message)" -ForegroundColor DarkGray }
}

# --- Unblock files downloaded from the internet (GitHub zip) --------------
# Windows marks every file in a downloaded zip as "from the internet", and the
# RemoteSigned execution policy then asks before each one is loaded. Removing
# that mark once here stops the prompts for the rest of the files.
if ($env:OS -eq 'Windows_NT') {   # $IsWindows does not exist in Windows PowerShell 5.1
    Get-ChildItem -Path $ScriptRoot -Recurse -File -Include '*.ps1','*.psm1','*.psd1' |
        Unblock-File -ErrorAction SilentlyContinue
}

# --- Windows PowerShell 5.1: allow TLS 1.2 for downloads (Microsoft Learn, GitHub)
# and raise the function / variable limits (default 4096): the Microsoft Graph
# modules can exceed it ("function capacity 4096 has been exceeded").
if ($PSVersionTable.PSEdition -eq 'Desktop') {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $global:MaximumFunctionCount = 32768; $global:MaximumVariableCount = 32768
    $script:MaximumFunctionCount = 32768; $script:MaximumVariableCount = 32768
}

# --- PowerShell 7: started in Windows PowerShell 5.1, start again in pwsh ----
if ($PSVersionTable.PSEdition -eq 'Desktop' -and -not $WindowsPowerShell -and $Mode -ne 'UpdatePowerShell') {
    foreach ($f in 'Read-AutodocAnswer.ps1', 'Update-AutodocPowerShell.ps1', 'Start-AutodocInPowerShell7.ps1') { . (Join-Path $EntraRoot "Functions\Core\$f") }
    $relaunchArgs = @{}; foreach ($k in $PSBoundParameters.Keys) { $relaunchArgs[$k] = $PSBoundParameters[$k] }
    if (Start-AutodocInPowerShell7 -ScriptPath $PSCommandPath -BoundParameters $relaunchArgs) { return }
}

# --- Load configuration + functions from the Entra module -----------------
$Settings = Import-PowerShellDataFile (Join-Path $EntraRoot 'Config\Settings.psd1')
. (Join-Path $EntraRoot 'Config\Paths.ps1')
Get-ChildItem (Join-Path $EntraRoot 'Functions') -Recurse -Filter '*.ps1' |
    ForEach-Object { . $_.FullName }
Get-ChildItem (Join-Path $OnPremRoot 'Functions') -Recurse -Filter '*.ps1' -ErrorAction SilentlyContinue |
    ForEach-Object { . $_.FullName }

$registry        = Get-CollectorRegistry
$selectedFormats = if ($Formats) { @($Formats) } else { @('Csv','Json','Excel') }

# --- Dispatcher: turns a GUI request (or a parameter set) into work --------
$runAction = {
    param($request)

    switch ($request.Action) {
        'ReportDocs' {
            $fmts = @($request.Formats)
            if (-not $fmts -or $fmts.Count -eq 0) {
                Write-Host "No formats selected - tick at least one (Excel, SVG, HTML, Word)." -ForegroundColor Yellow
            } else {
                foreach ($fmt in $fmts) {
                    Invoke-AutodocReport -EntraRoot $EntraRoot -Kind $fmt -SourceFolder $request.SourceFolder -Areas @($request.Areas | Where-Object { $_ }) `
                        -WordLanguage $request.WordLanguage -WordCompanyLogo $request.WordCompanyLogo -WordClientLogo $request.WordClientLogo
                }
            }
        }
        'UpdatePowerShell' { Update-AutodocPowerShell }
        'InstallModules' { Install-AutodocModules -Settings $Settings }
        'Connect' { Connect-AutodocGraph -EntraRoot $EntraRoot -Settings $Settings }
        'CollectOnPrem' {
            Invoke-OnPremCollect -OnPremRoot $OnPremRoot -Parts @($request.Parts) -AdServer "$($request.AdServer)" `
                -Servers @($request.Servers) -DhcpServers @($request.DhcpServers | Where-Object { $_ }) -DnsServers @($request.DnsServers | Where-Object { $_ }) -AdfsServers @($request.AdfsServers) -IisServers @($request.IisServers) `
                -WapServers @($request.WapServers) -SharePointServer "$($request.SharePointServer)" -Formats @($request.Formats)
        }
        default {
            Invoke-AutodocCollect -EntraRoot $EntraRoot -Settings $Settings -Registry $registry `
                                  -Selected @($request.Collectors) -Formats $request.Formats -TargetFolder $request.TargetFolder
        }
    }
}

# --- Headless modes (no GUI) ----------------------------------------------
if     ($Mode -eq 'UpdatePowerShell') { & $runAction ([pscustomobject]@{ Action = 'UpdatePowerShell' }); return }
elseif ($Mode -eq 'InstallModules') { & $runAction ([pscustomobject]@{ Action = 'InstallModules' }); return }
elseif ($OnPrem) {
    & $runAction ([pscustomobject]@{ Action = 'CollectOnPrem'; Parts = @($OnPrem); AdServer = $AdServer; Servers = @($Servers); DhcpServers = @($DhcpServers); DnsServers = @($DnsServers); AdfsServers = @($AdfsServers); IisServers = @($IisServers); WapServers = @($WapServers); SharePointServer = $SharePointServer
                                     Formats = $(if ($Formats) { @($Formats) } else { @('Json', 'Csv', 'Excel') }) }); return
}
elseif ($Mode -eq 'Report') {
    & $runAction ([pscustomobject]@{ Action = 'ReportDocs'; Formats = $(if ($Documents) { @($Documents) } else { @('Excel') }); SourceFolder = $SourceFolder; Areas = @($Areas); WordLanguage = $WordLanguage; WordCompanyLogo = ''; WordClientLogo = '' }); return
}
elseif ($Collectors)        { & $runAction ([pscustomobject]@{ Action = 'Collect'; Collectors = @($Collectors);   Formats = $selectedFormats }); return }
elseif ($All -or $NoGui -or $Mode -eq 'Collect') {
                              & $runAction ([pscustomobject]@{ Action = 'Collect'; Collectors = @($registry.Key); Formats = $selectedFormats }); return }

# --- GUI mode: window stays open, Run calls back into $runAction ----------
$script:AutodocGuiShown = $false
try {
    Show-CollectorPicker -Registry $registry `
                         -XamlPath (Join-Path $ScriptRoot 'Config\CollectorPicker.xaml') `
                         -ExportsRoot $ExportsRoot `
                         -OnRun $runAction
}
catch {
    if ($script:AutodocGuiShown) {
        # the window was open: report why it closed, never start a new collection on its own
        Write-Host "The Autodoc window closed because of an error: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red
        if ($_.ScriptStackTrace) { Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray }
        Write-Host "Files already written are in $ExportsRoot. Start Autodoc again to continue." -ForegroundColor Yellow
    }
    else {
        Write-Host "GUI unavailable ($($_.Exception.Message)) - collecting all sections." -ForegroundColor Yellow
        & $runAction ([pscustomobject]@{ Action = 'Collect'; Collectors = @($registry.Key); Formats = $selectedFormats })
    }
}
