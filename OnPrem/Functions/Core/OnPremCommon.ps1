# Shared parts of the on-premises collection: paths, running a script block on
# a server (here or through PowerShell remoting), and writing a dataset.

function New-OnPremPaths {
    <#
        Builds the paths of one on-premises run and creates the export folder:
        OnPrem\files\exports\<yyyy-MM-dd_HH.mm.ss> with rawDataJson, rawDataCsv
        and rawDataExcel. Returns a hashtable in the same shape as the Entra
        paths, so Export-InventoryData can write the datasets.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Root,
        [string[]]$Formats = @('Json', 'Csv', 'Excel')
    )
    $stamp = Get-Date -Format 'yyyy-MM-dd_HH.mm.ss'
    $export = Join-Path (Join-Path (Join-Path $Root 'files') 'exports') $stamp
    $paths = @{
        Root     = $Root
        RunStamp = $stamp
        FileDate = Get-Date -Format 'yyyy-MM-dd'
        Logs     = Join-Path (Join-Path $Root 'files') 'logs'
        Export   = $export
        Json     = Join-Path $export 'rawDataJson'
        Csv      = Join-Path $export 'rawDataCsv'
        Excel    = Join-Path $export 'rawDataExcel'
        Formats  = @($Formats)
    }
    foreach ($f in @($paths.Logs, $paths.Export, $paths.Json, $paths.Csv, $paths.Excel)) {
        if (-not (Test-Path -LiteralPath $f)) { New-Item -Path $f -ItemType Directory -Force | Out-Null }
    }
    $paths.TranscriptFile = Join-Path $paths.Logs "AutodocOnPrem - $stamp.txt"
    $paths
}

function Test-OnPremLocalName {
    <# True when the name is empty or means this computer. #>
    param([string]$Name)
    if (-not $Name -or $Name -in @('.', 'localhost', '127.0.0.1', '::1')) { return $true }
    $here = "$env:COMPUTERNAME"
    if (-not $here) { return $false }
    ($Name -ieq $here) -or ($Name -like "$here.*")
}

function Invoke-OnPremCommand {
    <#
        Runs a script block on a server: here when the name means this
        computer, otherwise with Invoke-Command (PowerShell remoting, WinRM).
        Errors are thrown with -ErrorAction Stop, so the caller reports them.
        The remoting properties (PSComputerName, RunspaceId) are removed.
    #>
    [CmdletBinding()]
    param(
        [string]$ComputerName,
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [object[]]$ArgumentList = @(),
        [pscredential]$Credential
    )
    if (Test-OnPremLocalName $ComputerName) { return (& $ScriptBlock @ArgumentList) }
    $p = @{ ComputerName = $ComputerName; ScriptBlock = $ScriptBlock; ErrorAction = 'Stop' }
    if ($ArgumentList.Count) { $p.ArgumentList = $ArgumentList }
    if ($Credential) { $p.Credential = $Credential }
    Invoke-Command @p | Select-Object -Property * -ExcludeProperty PSComputerName, RunspaceId, PSShowComputerName
}

function Get-OnPremRows {
    <#
        The rows of one dataset from a result returned by a server: removes the
        remoting properties and adds the server name as the first column.
    #>
    param($Items, [string]$ComputerName)
    foreach ($i in @($Items)) {
        if ($null -eq $i) { continue }
        $o = [ordered]@{ ComputerName = $ComputerName }
        foreach ($p in $i.PSObject.Properties) {
            if ($p.Name -in 'PSComputerName', 'RunspaceId', 'PSShowComputerName') { continue }
            $o[$p.Name] = $p.Value
        }
        [pscustomobject]$o
    }
}

function Write-OnPremDataset {
    <#
        Writes one dataset (JSON, CSV and Excel as chosen). A dataset with no
        rows is not written; the documentation then shows that no data was
        collected for it.
    #>
    param([object[]]$Data, [Parameter(Mandatory)][string]$BaseName, [Parameter(Mandatory)][hashtable]$Paths)
    $rows = @($Data | Where-Object { $null -ne $_ })
    if (-not $rows.Count) { Write-Host "  $($BaseName): no rows" -ForegroundColor DarkGray; return }
    try {
        Export-InventoryData -Data $rows -BaseName $BaseName -Paths $Paths
        Write-Host "  $($BaseName): $($rows.Count) row(s)" -ForegroundColor DarkGreen
    }
    catch { Write-Host "ERROR: Writing $BaseName failed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
}

function ConvertTo-OnPremDate {
    <# ISO date text (yyyy-MM-dd HH:mm) or empty. #>
    param($Value)
    if ($null -eq $Value -or "$Value" -eq '') { return '' }
    try { ([datetime]$Value).ToString('yyyy-MM-dd HH:mm') } catch { "$Value" }
}
