function Invoke-AutodocReport {
    <#
        STEP 2 wrapper - runs a report builder with a transcript, so report runs
        are logged the same way collections are. The log lands next to the
        collection logs in Entra\files\logs.
        An on-premises export (AD*, Server*, Adfs*, Iis* datasets) is built with
        the on-premises builders instead, once per area in -Areas (AD,
        Servers, SharePoint; empty = every area with data), and logged in
        OnPrem\files\logs.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$EntraRoot,
        [Parameter(Mandatory)][ValidateSet('Excel','Svg','Word','Html')][string]$Kind,
        [string]$SourceFolder,
        [string[]]$Areas,
        [string]$WordLanguage,
        [string]$WordCompanyLogo,
        [string]$WordClientLogo
    )

    $exportsRoot = Join-Path $EntraRoot 'files\exports'
    $src = Resolve-AutodocSource -SourceFolder $SourceFolder -ExportsRoot $exportsRoot
    # a PDF copy of a Word document, into Report\pdf next to the PDF copies of the maps
    $wordPdf = {
        param($docs)
        foreach ($docx in @($docs | Where-Object { "$_" -like '*.docx' -and (Test-Path -LiteralPath "$_") })) {
            $pdf = Join-Path (Join-Path (Split-Path (Split-Path "$docx")) 'pdf') ([System.IO.Path]::GetFileNameWithoutExtension("$docx") + '.pdf')
            Write-Host "  Word -> PDF: $([System.IO.Path]::GetFileName($pdf))..."
            if (Convert-DocxToPdf -DocxPath "$docx" -PdfPath $pdf) { Write-Host "  PDF: $pdf" -ForegroundColor DarkGreen }
        }
    }
    $onPrem = Test-OnPremExport -Folder $src
    $logFolder = if ($onPrem) { Join-Path (Join-Path (Split-Path $EntraRoot) 'OnPrem') 'files\logs' } else { Join-Path $EntraRoot 'files\logs' }
    if (-not (Test-Path $logFolder)) { New-Item -Path $logFolder -ItemType Directory -Force | Out-Null }

    $stamp   = Get-Date -Format 'yyyy-MM-dd_HH.mm.ss'
    $logFile = Join-Path $logFolder "Report-$Kind - $stamp.txt"

    Start-Transcript -Path $logFile -Force | Out-Null
    # the document language: Word, Excel, maps and HTML follow the same choice
    Set-AdDocLanguage -Language $WordLanguage
    try {
        Write-Host "Report run: $Kind$(if ($onPrem) { ' (on-premises)' })    $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')" -ForegroundColor Cyan
        if ($src -and -not $onPrem) {
            Write-ExportReadme -ExportFolder $src | Out-Null   # refresh the export README
            # Keep the service-limits config current (in Entra\Config), live from
            # Microsoft when reachable. A refresh failure must never break a report.
            try {
                $limitsConfig = Join-Path (Split-Path (Split-Path $PSScriptRoot)) 'Config/EntraServiceLimits.json'
                Update-EntraServiceLimits -OutputPath $limitsConfig | Out-Null
            }
            catch { Write-Host "  Service limits: refresh skipped ($($_.Exception.Message))." -ForegroundColor DarkYellow }
        }
        $extra = @{}
        if ($src) { $extra['SourceFolder'] = $src }
        $outFolder = $null   # folder to open in Explorer once the build succeeds

        if ($onPrem) {
            Write-Host "Building from the on-premises export: $src" -ForegroundColor Cyan
            $have = @((Get-OnPremReportData -SourceFolder $src).Areas)
            $todo = if (@($Areas | Where-Object { $_ }).Count) { @($Areas | Where-Object { $have -contains $_ }) } else { $have }
            foreach ($a in @($Areas | Where-Object { $_ -and $have -notcontains $_ })) { Write-Host "  $(Get-OnPremAreaName -Area $a): no data in this export - skipped." -ForegroundColor Yellow }
            if (-not $todo.Count) { throw "None of the chosen areas has data in $src." }
            foreach ($area in $todo) {
                $an = Get-OnPremAreaName -Area $area
                Write-Host "Area: $an" -ForegroundColor Cyan
                switch ($Kind) {
                    'Excel' { Build-OnPremExcelReport -SourceFolder $src -Area $area | Out-Null; $outFolder = Join-Path $src 'Report\excelkpi' }
                    'Svg' {
                        $maps = @(Build-OnPremSvgMaps -SourceFolder $src -Area $area)
                        $pdfFolder = Join-Path $src 'Report\pdf'; $pdfMade = 0
                        foreach ($svgFile in $maps) {
                            if (Convert-SvgToPdf -SvgPath $svgFile -PdfPath (Join-Path $pdfFolder ([System.IO.Path]::GetFileNameWithoutExtension($svgFile) + '.pdf'))) { $pdfMade++ }
                        }
                        if ($pdfMade -gt 0) { Write-Host "  PDF copies: $pdfMade maps -> $pdfFolder" -ForegroundColor DarkGreen }
                        $outFolder = Join-Path $src 'Report\svg'
                    }
                    'Word' {
                        $wx = @{}
                        if ($WordLanguage)    { $wx['Language'] = $WordLanguage }
                        if ($WordCompanyLogo) { $wx['ConsultantLogo'] = $WordCompanyLogo }
                        if ($WordClientLogo)  { $wx['CustomerLogo'] = $WordClientLogo }
                        & $wordPdf @(Build-OnPremWordReport -SourceFolder $src -Area $area @wx)
                        $outFolder = Join-Path $src 'Report\word'
                    }
                    'Html' {
                        Build-OnPremSvgMaps -SourceFolder $src -Area $area | Out-Null      # the maps the page shows
                        Build-OnPremHtmlReport -SourceFolder $src -Area $area | Out-Null
                        $outFolder = Join-Path $src 'Report\html'
                    }
                }
            }
            Write-Host "Done. Files: $outFolder" -ForegroundColor Green
        }
        else { switch ($Kind) {
            'Excel' {
                Build-EntraExcelReport -ExportsRoot $exportsRoot @extra | Out-Null
                if ($src) { $outFolder = Join-Path $src 'Report\excelkpi' }
            }
            'Svg' {
                # SVG files only (all maps), into the svg folder.
                if (-not $src) {
                    Write-Host "No export folder to build a map from - run a collection first." -ForegroundColor Yellow
                } else {
                    Write-Host "Building SVG maps from: $src" -ForegroundColor Cyan
                    Build-EntraSvgMaps -SourceFolder $src | Out-Null
                    Write-SvgReadme -SvgFolder (Join-Path $src 'Report\svg')                 # README describing the SVG files
                    # PDF copies of every map, into a pdf subfolder.
                    $svgFolder = Join-Path $src 'Report\svg'
                    $pdfFolder = Join-Path $src 'Report\pdf'
                    $pdfMade = 0
                    foreach ($svgFile in Get-ChildItem -Path $svgFolder -Filter '*.svg' -ErrorAction SilentlyContinue) {
                        $pdfPath = Join-Path $pdfFolder ($svgFile.BaseName + '.pdf')
                        if (Convert-SvgToPdf -SvgPath $svgFile.FullName -PdfPath $pdfPath) { $pdfMade++ }
                    }
                    if ($pdfMade -gt 0) { Write-Host "  PDF copies: $pdfMade maps -> $pdfFolder" -ForegroundColor DarkGreen }
                    Write-Host ""
                    Write-Host "Done. SVG files: $(Join-Path $src 'Report\svg')" -ForegroundColor Green
                    $outFolder = Join-Path $src 'Report\svg'
                }
            }
            'Word'  {
                $wx = @{}
                if ($WordLanguage)    { $wx['Language'] = $WordLanguage }
                if ($WordCompanyLogo) { $wx['ConsultantLogo'] = $WordCompanyLogo }
                if ($WordClientLogo)  { $wx['CustomerLogo'] = $WordClientLogo }
                $built = @(Build-EntraWordReport -ExportsRoot $exportsRoot @extra @wx)
                $built
                & $wordPdf $built
                if ($src) { $outFolder = Join-Path $src 'Report\word' }
            }
            'Html'  {
                if (-not $src) {
                    Write-Host "No export folder to build an HTML report from - run a collection first." -ForegroundColor Yellow
                } else {
                    Write-Host "Building HTML report from: $src" -ForegroundColor Cyan
                    Build-EntraSvgMaps    -SourceFolder $src | Out-Null   # ensure the maps exist
                    Build-EntraHtmlReport -SourceFolder $src | Out-Null   # inline them into one HTML
                    $outFolder = Join-Path $src 'Report\html'
                }
            }
        } }

        # open the folder holding the freshly built files
        if ($outFolder -and (Test-Path $outFolder)) {
            try { Start-Process -FilePath explorer.exe -ArgumentList "`"$outFolder`"" -ErrorAction SilentlyContinue }
            catch { Write-Host "  (couldn't open $outFolder : $($_.Exception.Message))" -ForegroundColor DarkGray }
        }
    }
    catch {
        Write-Host "Report failed: $($_.Exception.Message)" -ForegroundColor Red
        Write-Host $_.ScriptStackTrace -ForegroundColor DarkGray
    }
    finally {
        Set-AdDocLanguage -Language 'en'
        Write-Host "Log: $logFile" -ForegroundColor DarkGray
        Stop-Transcript | Out-Null
    }
}
