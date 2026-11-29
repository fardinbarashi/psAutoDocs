function Invoke-OnPremCollect {
    <#
        On-premises: collects the chosen parts into a new export folder
        (OnPrem\files\exports\<stamp>). The documents (Excel, maps, HTML,
        Word) are built from it under Generate documents, as for Entra ID.
        The run is logged in OnPrem\files\logs.
          -Parts         any of AD, Server, Dhcp, Dns, Adfs, Iis, Wap, SharePoint
          -AdServer      domain or domain controller to start from (empty =
                         the domain of this computer)
          -Servers       Windows servers to document (empty = this computer)
          -DhcpServers   DHCP servers (empty = this computer)
          -DnsServers    DNS servers (empty = this computer)
          -AdfsServers   AD FS servers (empty = this computer)
          -IisServers    IIS servers (empty = this computer)
          -WapServers    Web Application Proxy servers (empty = this computer)
          -SharePointServer  one server in the SharePoint farm (empty = this computer)
          -Formats       Json is always written; Csv and Excel as chosen
                         (Excel needs the ImportExcel module)
        A part that fails is reported and the other parts continue. When no
        part could be collected the run stops with an error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$OnPremRoot,
        [Parameter(Mandatory)][ValidateSet('AD', 'Server', 'Dhcp', 'Dns', 'Adfs', 'Iis', 'Wap', 'SharePoint')][string[]]$Parts,
        [string]$AdServer,
        [string[]]$Servers = @(),
        [string[]]$DhcpServers = @(),
        [string[]]$DnsServers = @(),
        [string[]]$AdfsServers = @(),
        [string[]]$IisServers = @(),
        [string[]]$WapServers = @(),
        [string]$SharePointServer,
        [string[]]$Formats = @('Json', 'Csv', 'Excel'),
        [pscredential]$Credential
    )

    $fmts = @(@('Json') + @($Formats) | Select-Object -Unique)
    if ($fmts -contains 'Excel' -and -not (Get-Command -Name Export-Excel -ErrorAction SilentlyContinue)) {
        try { Import-Module ImportExcel -ErrorAction Stop } catch { Write-Host "ImportExcel could not be loaded: $(Get-AutodocErrorDetail $_)" -ForegroundColor DarkGray }
        if (-not (Get-Command -Name Export-Excel -ErrorAction SilentlyContinue)) {
            Write-Host "The ImportExcel module is not installed - the data is written as JSON and CSV only." -ForegroundColor Yellow
            $fmts = @($fmts | Where-Object { $_ -ne 'Excel' })
        }
    }
    $paths = New-OnPremPaths -Root $OnPremRoot -Formats $fmts
    Start-Transcript -Path $paths.TranscriptFile -Force | Out-Null
    try {
        Write-Host "On-premises collection    $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
        Write-Host "Export folder: $($paths.Export)"
        $titles = [ordered]@{ AD = 'Active Directory'; Server = 'Windows servers'; Dhcp = 'DHCP'; Dns = 'DNS'; Adfs = 'AD FS'; Iis = 'IIS'; Wap = 'Web Application Proxy'; SharePoint = 'SharePoint Server' }
        $result = [ordered]@{}
        foreach ($part in $titles.Keys) {
            if ($Parts -notcontains $part) { continue }
            Write-Host ""
            Write-Host "==================== $($titles[$part]) ====================" -ForegroundColor Cyan
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $failed = 0
            try {
                $failed = switch ($part) {
                    'AD'     { Export-OnPremAD -Paths $paths -Server $AdServer -Credential $Credential }
                    'Server' { Export-OnPremServer -Paths $paths -ComputerName $Servers -Credential $Credential }
                    'Dhcp'   { Export-OnPremDhcp -Paths $paths -ComputerName $DhcpServers -Credential $Credential }
                    'Dns'    { Export-OnPremDns -Paths $paths -ComputerName $DnsServers -Credential $Credential }
                    'Adfs'   { Export-OnPremAdfs -Paths $paths -ComputerName $AdfsServers -Credential $Credential }
                    'Iis'    { Export-OnPremIis -Paths $paths -ComputerName $IisServers -Credential $Credential }
                    'Wap'    { Export-OnPremWap -Paths $paths -ComputerName $WapServers -Credential $Credential }
                    'SharePoint' { Export-OnPremSharePoint -Paths $paths -ComputerName $SharePointServer -Credential $Credential }
                }
                $failed = [int](@($failed)[-1])
            }
            catch { $failed = 1; Write-Host "ERROR: $($titles[$part]): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
            $result[$part] = $failed
            Write-Host "  done in $([math]::Round($sw.Elapsed.TotalSeconds, 1)) s" -ForegroundColor DarkGray
        }

        $files = @(Get-ChildItem -LiteralPath $paths.Json -Filter '*.json' -ErrorAction SilentlyContinue)
        Write-Host ""
        Write-Host "Summary: $($files.Count) datasets written." -ForegroundColor Cyan
        foreach ($k in $result.Keys) { Write-Host "  $($titles[$k]): $(if ($result[$k]) { "$($result[$k]) part(s) with errors - see the lines marked ERROR" } else { 'OK' })" -ForegroundColor $(if ($result[$k]) { 'Yellow' } else { 'DarkGreen' }) }
        if (-not $files.Count) {
            # an export with no data is not kept, so it is never offered as the latest export
            try { Remove-Item -LiteralPath $paths.Export -Recurse -Force -ErrorAction Stop } catch { Write-Host "WARNING: The empty export folder could not be removed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
            throw "No on-premises data was collected - see the errors above."
        }

        Write-Host ""
        Write-Host "Done. Export folder: $($paths.Export)" -ForegroundColor Green
        Write-Host "Build the documents under Generate documents (or -Mode Report -SourceFolder <export folder>)." -ForegroundColor Green
    }
    finally {
        Write-Host "Log: $($paths.TranscriptFile)" -ForegroundColor DarkGray
        Stop-Transcript | Out-Null
    }
}
