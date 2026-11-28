# Autodoc v1.0
function Build-EntraRecommendationReport {
    <#
        Builds the recommendation set into <export>\Report\recommendations,
        all with the same name and timestamp, "Rekommendation yyyy-MM-dd HHmm"
        ("Recommendation ..." in English):
          .json         the proposals - the data the other
                        files are built from (rebuild later with -DataJson)
          .svg / .pdf   map: one card per area, coloured by highest severity
          .xlsx         proposals and affected objects
          .docx         the document (with the map)
        Step 1 computes the proposals from the export's JSON (no Graph calls) and
        saves them as JSON; step 2 builds every file from that JSON file.
    #>
    [CmdletBinding()]
    param(
        [string]$SourceFolder,
        # Rebuild Word, Excel and map from an earlier .json instead of the export
        [string]$DataJson,
        [string]$Language = 'sv',
        [string]$ConsultantLogo,
        [string]$CustomerLogo
    )

    if (-not $SourceFolder -and -not $DataJson) { throw 'Give -SourceFolder (an export) or -DataJson (an earlier result).' }
    $cfgPath = Join-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot))) 'Config\Recommendations.json'
    $cfgAll = Read-AutodocJson -Path $cfgPath -AsHashtable
    $names = $cfgAll.Text.FileName
    $lang = if ("$Language" -eq 'en') { 'en' } else { 'sv' }
    $stamp = Get-Date -Format 'yyyy-MM-dd HHmm'

    if ($DataJson) {
        # rebuild from an earlier result: the output lands next to that file, in
        # the file's language unless -Language is given
        Write-Host "Building Entra ID recommendations from: $DataJson" -ForegroundColor Cyan
        $data = if ($PSBoundParameters.ContainsKey('Language')) { Import-RecommendationData -Path $DataJson -Language $lang } else { Import-RecommendationData -Path $DataJson }
        $lang = $data.Language
        $name = "$($names[$lang])"; if (-not $name) { $name = 'Recommendation' }
        if (-not $SourceFolder -and $data.SourceFolder -and (Test-Path $data.SourceFolder)) { $SourceFolder = $data.SourceFolder }
        $outDir = Split-Path $DataJson -Parent
        $base = Join-Path $outDir "$name $stamp"
        if (Test-Path "$base.docx") { $base = Join-Path $outDir "$name $(Get-Date -Format 'yyyy-MM-dd HHmmss')" }
        $jsonPath = $DataJson
    }
    else {
        $name = "$($names[$lang])"; if (-not $name) { $name = 'Recommendation' }
        Write-Host "Building $name from: $SourceFolder" -ForegroundColor Cyan
        $outDir = Join-Path $SourceFolder 'Report\recommendations'
        if (-not (Test-Path $outDir)) { New-Item -ItemType Directory -Path $outDir -Force | Out-Null }
        $base = Join-Path $outDir "$name $stamp"
        # two runs in the same minute: keep both
        if (Test-Path "$base.json") { $base = Join-Path $outDir "$name $(Get-Date -Format 'yyyy-MM-dd HHmmss')" }
        # step 1: proposals from the export JSON -> one JSON file
        $jsonPath = Save-RecommendationData -Data (Get-RecommendationData -SourceFolder $SourceFolder -Language $lang) -Path "$base.json" -SourceFolder $SourceFolder
        Write-Host "  Data: $jsonPath" -ForegroundColor DarkGreen
        # step 2: everything below is built from that file
        $data = Import-RecommendationData -Path $jsonPath
    }

    # the file name (without folder) for the cover and the system document
    $data | Add-Member -NotePropertyName FileBase -NotePropertyValue (Split-Path $base -Leaf) -Force
    $result = [ordered]@{ Json = $jsonPath; Svg = $null; Pdf = $null; Excel = $null; Word = $null }

    # map first, so the Word file can embed it
    try {
        $result.Svg = Build-EntraRecommendationMapSvg -Data $data -Path "$base.svg"
        if (Convert-SvgToPdf -SvgPath $result.Svg -PdfPath "$base.pdf") { $result.Pdf = "$base.pdf" }
        Write-Host "  Map: $($result.Svg)" -ForegroundColor DarkGreen
    } catch { Write-Host "  Map failed: $($_.Exception.Message)" -ForegroundColor Red }

    try {
        $result.Excel = Build-EntraRecommendationExcelReport -Data $data -Path "$base.xlsx" -SourceFolder $SourceFolder
        Write-Host "  Excel: $($result.Excel)" -ForegroundColor DarkGreen
    } catch { Write-Host "  Excel failed: $($_.Exception.Message)" -ForegroundColor Red }

    try {
        $png = $null
        if ($result.Svg) {
            $png = Join-Path ([System.IO.Path]::GetTempPath()) ("secmap_" + [guid]::NewGuid().ToString('N') + '.png')
            if (-not (Convert-SvgToPng -SvgPath $result.Svg -PngPath $png)) { $png = $null }
        }
        $result.Word = Build-EntraRecommendationWordReport -Data $data -Path "$base.docx" -SourceFolder $SourceFolder -MapPng $png `
            -ConsultantLogo $ConsultantLogo -CustomerLogo $CustomerLogo
        if ($png -and (Test-Path $png)) { Remove-Item -LiteralPath $png -Force -ErrorAction SilentlyContinue }
        Write-Host "  Word: $($result.Word)" -ForegroundColor DarkGreen
    } catch { Write-Host "  Word failed: $($_.Exception.Message)" -ForegroundColor Red }

    $sev = @($data.SevOrder | ForEach-Object { $s = $_; "$s $(@($data.Improvements | Where-Object Severity -eq $s).Count)" }) -join ', '
    Write-Host ""
    $done = "$($data.Config.Text.Console_Done[$data.Language])"
    Write-Host "  $done  ($(@($data.Improvements).Count): $sev)" -ForegroundColor Green
    Write-Host "  $(if ($data.Language -eq 'sv') { 'Ändra förslagen i JSON-filen och bygg om med' } else { 'Edit the proposals in the JSON file and rebuild with' }): Build-EntraRecommendationReport -DataJson `"$jsonPath`"" -ForegroundColor DarkGray
    return [pscustomobject]$result
}
