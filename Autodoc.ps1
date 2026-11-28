# Autodoc v1.0
<#
    Autodoc
    ------------------------------------------------------------------
    Documents a Microsoft Entra ID tenant with read-only Microsoft Graph
    calls: step 1 collects the data (JSON, CSV, Excel), step 2 builds the
    reports (Excel, SVG maps + PDF, HTML, Word, recommendations).

    Run modes:
      .\Autodoc.ps1                        # shows the GUI ( collect / Report)
      .\Autodoc.ps1 -All                   # collect every section, no GUI
      .\Autodoc.ps1 -Collectors UserInformation,ConditionalAccess    # collect only these datasets
      .\Autodoc.ps1 -All -Formats Excel    # collect everything, Excel output only
      .\Autodoc.ps1 -Mode Report           # step 2: build Excel charts from latest export
      .\Autodoc.ps1 -Mode UpdatePowerShell # install or update PowerShell 7 with winget
      .\Autodoc.ps1 -WindowsPowerShell     # stay in Windows PowerShell 5.1 (Graph 2.33.0 only)

    Started in Windows PowerShell 5.1, Autodoc starts itself again in
    PowerShell 7 with the same parameters (and offers to install it with
    winget when it is missing). Microsoft Graph 2.34 and later do not work
    in Windows PowerShell 5.1.

    Author : Fardin Barashi
    Requires -Version 7.4
#>

param(
    [ValidateSet('Collect','Report','UpdatePowerShell')][string]$Mode,   # bypass the GUI
    [string[]]$Collectors,   # collect only these registry keys
    [string[]]$Formats,      # any of: Csv, Json, Excel (default: all three)
    [switch]$All,            # collect everything without the GUI
    [switch]$NoGui,          # headless full collect (same as -All)
    [switch]$WindowsPowerShell   # stay in Windows PowerShell 5.1 instead of restarting in PowerShell 7
)

$ErrorActionPreference = 'Continue'
$ScriptRoot = $PSScriptRoot
$EntraRoot  = Join-Path $ScriptRoot 'Entra'
$ExportsRoot = Join-Path $EntraRoot 'files\exports'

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

$registry        = Get-CollectorRegistry
$selectedFormats = if ($Formats) { @($Formats) } else { @('Csv','Json','Excel') }

# --- Dispatcher: turns a GUI request (or a parameter set) into work --------
$runAction = {
    param($request)

    switch ($request.Action) {
        'ReportDocs' {
            $fmts = @($request.Formats)
            if (-not $fmts -or $fmts.Count -eq 0) {
                Write-Host "No formats selected - tick at least one (Excel, SVG, HTML, Word, Recommendations)." -ForegroundColor Yellow
            } else {
                foreach ($fmt in $fmts) {
                    Invoke-AutodocReport -EntraRoot $EntraRoot -Kind $fmt -SourceFolder $request.SourceFolder `
                        -WordLanguage $request.WordLanguage -WordCompanyLogo $request.WordCompanyLogo -WordClientLogo $request.WordClientLogo
                }
            }
        }
        'UpdatePowerShell' { Update-AutodocPowerShell }
        'Connect' { Connect-AutodocGraph -EntraRoot $EntraRoot -Settings $Settings }
        default {
            Invoke-AutodocCollect -EntraRoot $EntraRoot -Settings $Settings -Registry $registry `
                                  -Selected @($request.Collectors) -Formats $request.Formats -TargetFolder $request.TargetFolder
        }
    }
}

# --- Headless modes (no GUI) ----------------------------------------------
if     ($Mode -eq 'UpdatePowerShell') { & $runAction ([pscustomobject]@{ Action = 'UpdatePowerShell' }); return }
elseif ($Mode -eq 'Report') { & $runAction ([pscustomobject]@{ Action = 'ReportDocs'; Formats = @('Excel') }); return }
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
