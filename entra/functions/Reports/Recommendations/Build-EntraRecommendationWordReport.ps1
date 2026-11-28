# Autodoc v1.0
function Build-EntraRecommendationWordReport {
    <#
        "Entra ID recommendations" Word document (.docx), written as raw Office
        Open XML like the system documentation, so it needs neither Word nor an
        extra module. Same cover, footer and styles as the system document.

        Chapters: introduction, summary (with the map), priority actions, all
        improvement proposals per area, manual checks, next steps.
        Input is the object from Get-RecommendationData; texts come from
        Entra\Config\Recommendations.json and the cover/footer metadata
        from Entra\Config\WordReportProfile.json.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Path,
        [string]$SourceFolder,
        [string]$MapPng,
        [string]$ConsultantLogo,
        [string]$CustomerLogo
    )

    $cfg  = $Data.Config
    $lang = $Data.Language
    function TX($k) { $e = $cfg.Text[$k]; if ($e -and "$($e[$lang])") { "$($e[$lang])" } elseif ($e) { "$($e['en'])" } else { "[$k]" } }
    function SevName($s) { TX "Sev_$s" }
    $sevFill = @{ CRITICAL = '7A1B21'; HIGH = 'A4262C'; MEDIUM = 'F7E1C8'; INFO = 'E9EDF2' }
    $sevText = @{ CRITICAL = 'FFFFFF'; HIGH = 'FFFFFF'; MEDIUM = '7A4A0E'; INFO = '1B1F24' }

    # ---- profile (metadata that isn't in Graph), shared with the system document ----
    $entraRoot = Split-Path (Split-Path (Split-Path $PSScriptRoot))   # Functions\Reports\Recommendations -> Entra
    $prof = @{}
    $profilePath = Join-Path $entraRoot 'Config\WordReportProfile.json'
    if (Test-Path $profilePath) { try { $prof = Read-AutodocJson -Path $profilePath -AsHashtable } catch { $prof = @{} } }
    $tenant     = $Data.Tenant
    $consultant = if ("$($prof.ConsultantCompany)") { "$($prof.ConsultantCompany)" } else { '[Consultant]' }
    $author     = if ("$($prof.Author)") { "$($prof.Author)" } else { '[Author]' }
    $customer   = if ("$($prof.CustomerName)") { "$($prof.CustomerName)" } elseif ($tenant) { "$($tenant.TenantName)" } else { '[Customer]' }
    $docId      = if ("$($Data.Title)") { "$($Data.Title)" } else { TX 'FileName' }
    $version    = if ("$($prof.Version)") { "$($prof.Version)" } else { '1.0' }
    $today      = Get-Date -Format 'yyyy-MM-dd'
    $logoImgDir = Join-Path $entraRoot 'files\cache\logos'
    function CachedLogo($base) { if (Test-Path $logoImgDir) { $f = Get-ChildItem -Path $logoImgDir -Filter "$base.*" -ErrorAction SilentlyContinue | Select-Object -First 1; if ($f) { return $f.FullName } } ; return '' }
    $consultantLogo = if ($ConsultantLogo -and (Test-Path $ConsultantLogo)) { $ConsultantLogo } elseif (CachedLogo 'companylogo') { CachedLogo 'companylogo' } elseif ("$($prof.ConsultantLogo)" -and (Test-Path "$($prof.ConsultantLogo)")) { "$($prof.ConsultantLogo)" } else { '' }
    $customerLogo   = if ($CustomerLogo -and (Test-Path $CustomerLogo)) { $CustomerLogo } elseif (CachedLogo 'clientlogo') { CachedLogo 'clientlogo' } elseif ("$($prof.CustomerLogo)" -and (Test-Path "$($prof.CustomerLogo)")) { "$($prof.CustomerLogo)" } else { '' }
    function Num($n) { ([int]$n).ToString('N0', [Globalization.CultureInfo]::InvariantCulture) -replace ',', ' ' }

    # ---- OOXML building blocks ----
    function XmlEsc([string]$s) { if ($null -eq $s) { return '' }; $s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' }
    function Par {
        param([string]$Text = '', [string]$Style = '', [string]$Align = '', [switch]$Bold, [int]$Size = 0, [string]$Color = '')
        $ppr = ''; if ($Style) { $ppr += "<w:pStyle w:val='$Style'/>" }; if ($Align) { $ppr += "<w:jc w:val='$Align'/>" }
        $rpr = ''; if ($Bold) { $rpr += '<w:b/>' }; if ($Size) { $rpr += "<w:sz w:val='$Size'/><w:szCs w:val='$Size'/>" }; if ($Color) { $rpr += "<w:color w:val='$Color'/>" }
        $ppr = if ($ppr) { "<w:pPr>$ppr</w:pPr>" } else { '' }; $rpr = if ($rpr) { "<w:rPr>$rpr</w:rPr>" } else { '' }
        "<w:p>$ppr<w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc $Text)</w:t></w:r></w:p>"
    }
    function H1($t) { Par -Text $t -Style 'Heading1' }
    function Note($t) { Par -Text $t -Color '808080' }
    function BoldRuns($text, $phrases) {
        $rest = "$text"; $runs = ''
        while ($rest.Length) {
            $bestIdx = -1; $bestLen = 0
            foreach ($ph in $phrases) { if (-not $ph) { continue }; $i = $rest.IndexOf("$ph"); if ($i -ge 0 -and ($bestIdx -lt 0 -or $i -lt $bestIdx -or ($i -eq $bestIdx -and "$ph".Length -gt $bestLen))) { $bestIdx = $i; $bestLen = "$ph".Length } }
            if ($bestIdx -lt 0) { $runs += "<w:r><w:t xml:space='preserve'>$(XmlEsc $rest)</w:t></w:r>"; break }
            if ($bestIdx -gt 0) { $runs += "<w:r><w:t xml:space='preserve'>$(XmlEsc $rest.Substring(0, $bestIdx))</w:t></w:r>" }
            $runs += "<w:r><w:rPr><w:b/></w:rPr><w:t xml:space='preserve'>$(XmlEsc $rest.Substring($bestIdx, $bestLen))</w:t></w:r>"
            $rest = $rest.Substring($bestIdx + $bestLen)
        }
        $runs
    }
    function ParBold($text, $phrases) { "<w:p>$(BoldRuns $text $phrases)</w:p>" }
    function BulletBold($text, $phrases) { "<w:p><w:pPr><w:ind w:left='420' w:hanging='220'/></w:pPr><w:r><w:t xml:space='preserve'>&#8226;  </w:t></w:r>$(BoldRuns $text $phrases)</w:p>" }
    function H2($t) { Par -Text $t -Style 'Heading2' }
    function PageBreak { "<w:p><w:r><w:br w:type='page'/></w:r></w:p>" }
    function Tbl {
        param([object[]]$Rows, [int[]]$ColW, [switch]$Header, [switch]$BoldFirstCol)
        $total = ($ColW | Measure-Object -Sum).Sum
        $grid = ($ColW | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
        $trs = ''
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            $tcs = ''
            for ($c = 0; $c -lt $Rows[$r].Count; $c++) {
                $hdr = ($Header -and $r -eq 0)
                $dataIdx = if ($Header) { $r - 1 } else { $r }
                $shd = if ($hdr) { "<w:shd w:val='clear' w:color='auto' w:fill='0B2545'/>" } elseif ($dataIdx % 2 -eq 1) { "<w:shd w:val='clear' w:color='auto' w:fill='F2F2F2'/>" } else { '' }
                $b = ($hdr -or ($BoldFirstCol -and $c -eq 0))
                $col = if ($hdr) { "<w:color w:val='FFFFFF'/>" } else { '' }
                $rpr = if ($b -or $col) { "<w:rPr>$(if($b){'<w:b/>'})$col</w:rPr>" } else { '' }
                $tcs += "<w:tc><w:tcPr><w:tcW w:w='$($ColW[$c])' w:type='dxa'/>$shd</w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc "$($Rows[$r][$c])")</w:t></w:r></w:p></w:tc>"
            }
            $trs += "<w:tr>$tcs</w:tr>"
        }
        "<w:tbl><w:tblPr><w:tblW w:w='$total' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='BFBFBF'/><w:left w:val='single' w:sz='4' w:color='BFBFBF'/><w:bottom w:val='single' w:sz='4' w:color='BFBFBF'/><w:right w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideH w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideV w:val='single' w:sz='4' w:color='BFBFBF'/></w:tblBorders></w:tblPr><w:tblGrid>$grid</w:tblGrid>$trs</w:tbl>"
    }

    # ---- image building blocks (logos) ----
    $images = [System.Collections.Generic.List[object]]::new()
    $imgSeq = 0
    function Get-ImageSize($path) {
        try {
            $b = [System.IO.File]::ReadAllBytes($path)
            if ($b.Length -gt 24 -and $b[0] -eq 0x89 -and $b[1] -eq 0x50) {                     # PNG
                return @{ W = (([int]$b[16] -shl 24) -bor ([int]$b[17] -shl 16) -bor ([int]$b[18] -shl 8) -bor [int]$b[19]); H = (([int]$b[20] -shl 24) -bor ([int]$b[21] -shl 16) -bor ([int]$b[22] -shl 8) -bor [int]$b[23]) }
            }
            if ($b.Length -gt 4 -and $b[0] -eq 0xFF -and $b[1] -eq 0xD8) {                        # JPEG
                $i = 2
                while ($i -lt $b.Length - 8) {
                    if ($b[$i] -ne 0xFF) { $i++; continue }
                    $m = $b[$i + 1]
                    if ($m -ge 0xC0 -and $m -le 0xC3) { return @{ W = (([int]$b[$i + 7] -shl 8) -bor [int]$b[$i + 8]); H = (([int]$b[$i + 5] -shl 8) -bor [int]$b[$i + 6]) } }
                    $i += 2 + (([int]$b[$i + 2] -shl 8) -bor [int]$b[$i + 3])
                }
            }
        } catch {}
        return @{ W = 0; H = 0 }
    }
    function LogoDrawing($path, $maxWidthInch) {
        if (-not $path -or -not (Test-Path $path)) { return $null }
        $script:imgSeq++
        $ext = ([System.IO.Path]::GetExtension($path)).TrimStart('.').ToLower(); if ($ext -eq 'jpeg') { $ext = 'jpg' }
        $mediaName = "image$($script:imgSeq).$ext"; $relId = "rIdImg$($script:imgSeq)"
        $d = Get-ImageSize $path
        $wIn = $maxWidthInch; $hIn = if ($d.W -gt 0) { [math]::Round($maxWidthInch * $d.H / $d.W, 3) } else { [math]::Round($maxWidthInch * 0.4, 3) }
        $wEmu = [int]($wIn * 914400); $hEmu = [int]($hIn * 914400)
        $images.Add(@{ Path = $path; MediaName = $mediaName; RelId = $relId })
        $id = $script:imgSeq
        "<w:drawing><wp:inline distT='0' distB='0' distL='0' distR='0' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'><wp:extent cx='$wEmu' cy='$hEmu'/><wp:docPr id='$id' name='Logo$id'/><a:graphic xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:pic xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:nvPicPr><pic:cNvPr id='$id' name='Logo$id'/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed='$relId'/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x='0' y='0'/><a:ext cx='$wEmu' cy='$hEmu'/></a:xfrm><a:prstGeom prst='rect'><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"
    }


    function H3($t) { Par -Text $t -Style 'Heading3' }
    # table whose first column carries the severity colour (SevCol = column index, -1 = none)
    function SevTbl {
        param([object[]]$Rows, [int[]]$ColW, [string[]]$SevKeys, [int]$SevCol = 0, [switch]$NoHeader)
        $total = ($ColW | Measure-Object -Sum).Sum
        $grid = ($ColW | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
        $trs = ''
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            $tcs = ''
            for ($c = 0; $c -lt $Rows[$r].Count; $c++) {
                $hdr = ($r -eq 0 -and -not $NoHeader)
                $shd = if ($hdr) { "<w:shd w:val='clear' w:color='auto' w:fill='0B2545'/>" }
                       elseif ($c -eq $SevCol -and $SevKeys[$r] -and $sevFill[$SevKeys[$r]]) { "<w:shd w:val='clear' w:color='auto' w:fill='$($sevFill[$SevKeys[$r]])'/>" }
                       elseif ($r % 2 -eq 0) { "<w:shd w:val='clear' w:color='auto' w:fill='F4F6F9'/>" } else { '' }
                $rpr = if ($hdr) { "<w:rPr><w:b/><w:color w:val='FFFFFF'/></w:rPr>" } elseif ($c -eq $SevCol -and $SevKeys[$r] -and $sevText[$SevKeys[$r]]) { "<w:rPr><w:b/><w:color w:val='$($sevText[$SevKeys[$r]])'/></w:rPr>" } elseif ($NoHeader -and $c -eq 0) { '<w:rPr><w:b/></w:rPr>' } else { '' }
                $tcs += "<w:tc><w:tcPr><w:tcW w:w='$($ColW[$c])' w:type='dxa'/>$shd</w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc "$($Rows[$r][$c])")</w:t></w:r></w:p></w:tc>"
            }
            $trs += "<w:tr>$tcs</w:tr>"
        }
        "<w:tbl><w:tblPr><w:tblW w:w='$total' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='0B2545'/><w:left w:val='nil'/><w:bottom w:val='single' w:sz='4' w:color='E1E6EC'/><w:right w:val='nil'/><w:insideH w:val='single' w:sz='4' w:color='E1E6EC'/><w:insideV w:val='nil'/></w:tblBorders><w:tblCellMar><w:top w:w='40' w:type='dxa'/><w:left w:w='100' w:type='dxa'/><w:bottom w:w='40' w:type='dxa'/><w:right w:w='100' w:type='dxa'/></w:tblCellMar></w:tblPr><w:tblGrid>$grid</w:tblGrid>$trs</w:tbl>"
    }
    function Short($s, [int]$max) { $s = "$s"; if ($s.Length -gt $max) { $s.Substring(0, $max - 1) + '…' } else { $s } }

    $impr = @($Data.Improvements)
    $sb = [System.Text.StringBuilder]::new()

    # ---- cover ----
    $tName = if ($tenant -and "$($tenant.TenantName)") { "$($tenant.TenantName)" } else { $customer }
    $fileBase = if ("$($Data.FileBase)") { "$($Data.FileBase)" } else { [System.IO.Path]::GetFileNameWithoutExtension($Path) }
    $scopeText = TX 'Cover_Scope'
    $brief = @(@{ V = (Num $impr.Count); L = (TX 'Brief_Total'); C = 'D9822B' })
    foreach ($s in $Data.SevOrder) {
        $nS = @($impr | Where-Object Severity -eq $s).Count
        if ($s -eq 'CRITICAL' -and -not $nS) { continue }
        $brief += @{ V = (Num $nS); L = (SevName $s).ToLower(); C = $(switch ($s) { 'CRITICAL' { '7A1B21' } 'HIGH' { 'A4262C' } 'MEDIUM' { 'D9822B' } default { '9AA5B1' } }); VC = $(if ($s -in 'CRITICAL', 'HIGH') { 'A4262C' } else { '' }) }
    }
    $meta = @(
        , @((TX 'Cover_File'), "$fileBase.docx")
        , @((TX 'Cover_Customer'), $customer)
        , @((TX 'Cover_Tenant'), $(if ($tenant) { "$($tenant.PrimaryDomain)" } else { '' }))
        , @((TX 'Cover_Basis'), "Export $(if ($SourceFolder) { Split-Path $SourceFolder -Leaf } else { '' })")
        , @((TX 'Cover_By'), $author)
        , @((TX 'Cover_Class'), (TX 'Cover_ClassDefault'))
    )
    [void]$sb.Append((New-AdWordCover -Eyebrow (TX 'Cover_Eyebrow') -Accent 'D9822B' -Title $tName -Sub1 (TX 'Cover_Sub') -Sub2 $scopeText `
        -Meta $meta -BriefTitle (TX 'Cover_Brief') -Brief $brief -ConsultantDrawing (LogoDrawing $consultantLogo 1.6) -ConsultantText "[$("$consultant".Trim('[', ']')) logo]" `
        -CustomerDrawing (LogoDrawing $customerLogo 2.0) -FootLines @("$fileBase · $tName", (TX 'Cover_Belongs'))))

    # ---- table of contents ----
    [void]$sb.Append((Par -Text $(if ($lang -eq 'sv') { 'Innehåll' } else { 'Contents' }) -Style 'TOCHeading'))
    [void]$sb.Append("<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> TOC \o &quot;1-3&quot; \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t xml:space='preserve'>$(XmlEsc $(if ($lang -eq 'sv') { 'Högerklicka och välj Uppdatera fält.' } else { 'Right-click and choose Update Field.' }))</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>")
    [void]$sb.Append((PageBreak))

    # ---- 1 introduction ----
    [void]$sb.Append((H1 (TX 'Intro_H')))
    [void]$sb.Append((Par ((TX 'Intro_p1') -f $customer)))
    [void]$sb.Append((Par (TX 'Intro_p2')))
    [void]$sb.Append((Note ((TX 'Intro_p3') -f $(if ($SourceFolder) { Split-Path $SourceFolder -Leaf } else { '' }), $today)))

    # ---- 2 summary ----
    [void]$sb.Append((H1 (TX 'Summary_H')))
    $high = @($impr | Where-Object { $_.Severity -in 'CRITICAL', 'HIGH' })
    $sumText = (TX 'Sum_Auto') -f (Num $impr.Count), (Num $high.Count)
    [void]$sb.Append((Par $sumText))
    if ($high.Count) {
        [void]$sb.Append((H2 (TX 'High_H')))
        $rows = @(, @('#', (TX 'Proposal'), (TX 'Area'), (TX 'Count'))); $keys = @('')
        $k = 1
        foreach ($p in $high) { $rows += , @("$k", $p.Title, $p.AreaName, $(if ($p.Count) { Num $p.Count } else { '–' })); $keys += ''; $k++ }
        [void]$sb.Append((SevTbl -Rows $rows -ColW @(500, 5000, 2300, 1270) -SevKeys $keys -SevCol -1))
    }
    [void]$sb.Append((H2 (TX 'Area_H')))
    $sevShown = @($Data.SevOrder | Where-Object { $_ -ne 'CRITICAL' -or @($impr | Where-Object Severity -eq 'CRITICAL').Count })
    $areaRows = @(, (@((TX 'Area')) + @($sevShown | ForEach-Object { SevName $_ }) + @((TX 'Total'))))
    $areaList = foreach ($area in $Data.AreaOrder) {
        $items = @($impr | Where-Object Area -eq $area)
        if (-not $items.Count) { continue }
        $name = @($cfg.Areas[$area][$lang], $area) | Where-Object { $_ } | Select-Object -First 1
        , (@($name) + @($sevShown | ForEach-Object { $s = $_; "$(@($items | Where-Object Severity -eq $s).Count)" }) + @("$($items.Count)"))
    }
    foreach ($ar in @($areaList | Sort-Object { - [int]$_[-1] })) { $areaRows += , $ar }
    $wArea = 9070 - 1150 * ($sevShown.Count + 1)
    [void]$sb.Append((SevTbl -Rows $areaRows -ColW (@($wArea) + @(@(1150) * ($sevShown.Count + 1))) -SevKeys @() -SevCol -1))
    if ($MapPng -and (Test-Path $MapPng)) {
        $mapRun = LogoDrawing $MapPng 6.3
        if ($mapRun) { [void]$sb.Append((Par '')); [void]$sb.Append("<w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r>$mapRun</w:r></w:p>") }
    }

    # ---- 4 all proposals per area ----
    [void]$sb.Append((H1 (TX 'Impr_H')))
    [void]$sb.Append((Par (TX 'Impr_p')))
    foreach ($area in $Data.AreaOrder) {
        $items = @($impr | Where-Object Area -eq $area)
        if (-not $items.Count) { continue }
        [void]$sb.Append((H2 $items[0].AreaName))
        foreach ($p in $items) {
            [void]$sb.Append((H3 $p.Title))
            $objs = @($p.Objects | Where-Object { $_ })
            $objText = ''
            if ($objs.Count) {
                $names = @($objs | Select-Object -First 5 | ForEach-Object { $d = "$($_.Detail)"; if ($d -and $d.Length -le 40 -and $d -notmatch '@') { "$($_.Name) ($d)" } else { "$($_.Name)" } })
                $objText = ($names -join ', ') + $(if ($objs.Count -gt 5) { ' ' + ((TX 'Card_More') -f (Num ($objs.Count - 5))) } else { '' })
            }
            $sevCell = "<w:tc><w:tcPr><w:tcW w:w='1300' w:type='dxa'/><w:shd w:val='clear' w:color='auto' w:fill='$($sevFill[$p.Severity])'/><w:vAlign w:val='center'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/><w:jc w:val='center'/></w:pPr><w:r><w:rPr><w:b/><w:color w:val='$($sevText[$p.Severity])'/><w:sz w:val='16'/></w:rPr><w:t>$(XmlEsc (SevName $p.Severity).ToUpper())</w:t></w:r></w:p></w:tc>"
            $idCell = "<w:tc><w:tcPr><w:tcW w:w='7770' w:type='dxa'/><w:gridSpan w:val='2'/><w:vAlign w:val='center'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/><w:jc w:val='right'/></w:pPr><w:r><w:rPr><w:color w:val='5B6472'/><w:sz w:val='16'/></w:rPr><w:t>$(XmlEsc $p.Id)</w:t></w:r></w:p></w:tc>"
            $lines = @(@((TX 'Card_Finding'), $p.Finding), @((TX 'Card_Rec'), $p.Recommendation))
            if ($objText) { $lines += , @((TX 'Card_Objects'), $objText) }
            if ("$($p.Reference)") { $lines += , @((TX 'Card_ReadMore'), "$($p.Reference)") }
            $trs = "<w:tr>$sevCell$idCell</w:tr>"
            foreach ($ln in $lines) {
                $trs += "<w:tr><w:tc><w:tcPr><w:tcW w:w='2000' w:type='dxa'/><w:gridSpan w:val='2'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r><w:rPr><w:b/><w:color w:val='5B6472'/><w:sz w:val='19'/></w:rPr><w:t>$(XmlEsc $ln[0])</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w='7070' w:type='dxa'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r><w:rPr><w:sz w:val='19'/>$(if ($ln[0] -eq (TX 'Card_ReadMore')) { "<w:color w:val='0F6CBD'/>" })</w:rPr><w:t xml:space='preserve'>$(XmlEsc "$($ln[1])")</w:t></w:r></w:p></w:tc></w:tr>"
            }
            [void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w='9070' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='6' w:color='E1E6EC'/><w:left w:val='single' w:sz='6' w:color='E1E6EC'/><w:bottom w:val='single' w:sz='6' w:color='E1E6EC'/><w:right w:val='single' w:sz='6' w:color='E1E6EC'/><w:insideH w:val='nil'/><w:insideV w:val='nil'/></w:tblBorders><w:tblCellMar><w:top w:w='60' w:type='dxa'/><w:left w:w='140' w:type='dxa'/><w:bottom w:w='60' w:type='dxa'/><w:right w:w='140' w:type='dxa'/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w='1300'/><w:gridCol w:w='700'/><w:gridCol w:w='7070'/></w:tblGrid>$trs</w:tbl>")
            [void]$sb.Append((Par ''))
        }
        if (@($items | Where-Object { @($_.Objects).Count -gt 5 }).Count) { [void]$sb.Append((Note (TX 'Card_InExcel'))) }
    }

    # ---- 5 manual checks (settings Graph cannot read) ----
    $manual = @($Data.ManualChecks | Where-Object { $_ })
    if ($manual.Count) {
        [void]$sb.Append((H1 (TX 'Manual_H')))
        [void]$sb.Append((Par (TX 'Manual_p')))
        foreach ($m in $manual) {
            [void]$sb.Append((H3 "$($m.Title)"))
            [void]$sb.Append((SevTbl -Rows @(@((TX 'Why'), "$($m.Why)"), @((TX 'Where'), "$($m.Where)")) -ColW @(2200, 6800) -SevKeys @() -SevCol -1 -NoHeader))
            [void]$sb.Append((Par ''))
        }
    }

    # ---- 7 next steps ----
    [void]$sb.Append((H1 (TX 'Next_H')))
    [void]$sb.Append((Par (TX 'Next_p1')))
    [void]$sb.Append((Par (TX 'Next_p2')))
    [void]$sb.Append((Note (TX 'Next_p3')))

    $sectPr = "<w:sectPr><w:footerReference w:type='default' r:id='rId3'/><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1417' w:right='1417' w:bottom='1417' w:left='1417' w:header='708' w:footer='708' w:gutter='0'/></w:sectPr>"
    $bodyXml = $sb.ToString() + $sectPr

    # ---- fixed parts ----
    $documentXml = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n" +
    "<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><w:body>$bodyXml</w:body></w:document>"

    # footer with the metadata table + page number
    $pageField = "<w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r><w:r><w:t xml:space='preserve'> (</w:t></w:r><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r><w:r><w:t>)</w:t></w:r></w:p>"
    function FtrCell($w, $text, $bold) {
        $rpr = if ($bold) { '<w:rPr><w:b/><w:sz w:val=''16''/></w:rPr>' } else { '<w:rPr><w:sz w:val=''16''/></w:rPr>' }
        "<w:tc><w:tcPr><w:tcW w:w='$w' w:type='dxa'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc "$text")</w:t></w:r></w:p></w:tc>"
    }
    $fw = @(2400, 2400, 1500, 1000, 1700)
    $ftrHead = '<w:tr>' + (FtrCell $fw[0] 'Prepared by' $true) + (FtrCell $fw[1] 'Document ID' $true) + (FtrCell $fw[2] 'Date' $true) + (FtrCell $fw[3] 'Version' $true) + (FtrCell $fw[4] 'Page' $true) + '</w:tr>'
    $sidaCell = "<w:tc><w:tcPr><w:tcW w:w='$($fw[4])' w:type='dxa'/></w:tcPr>$pageField</w:tc>"
    $ftrVal = '<w:tr>' + (FtrCell $fw[0] $author $false) + (FtrCell $fw[1] $docId $false) + (FtrCell $fw[2] $today $false) + (FtrCell $fw[3] $version $false) + $sidaCell + '</w:tr>'
    $ftrGrid = ($fw | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
    $restW = $fw[1] + $fw[2] + $fw[3] + $fw[4]
    $ftrClass = '<w:tr>' + (FtrCell $fw[0] 'Informationsklass' $true) + "<w:tc><w:tcPr><w:tcW w:w='$restW' w:type='dxa'/><w:gridSpan w:val='4'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr></w:p></w:tc>" + '</w:tr>'
    $footerTbl = "<w:tbl><w:tblPr><w:tblW w:w='$(($fw|Measure-Object -Sum).Sum)' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='BFBFBF'/><w:bottom w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideH w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideV w:val='single' w:sz='4' w:color='BFBFBF'/></w:tblBorders></w:tblPr><w:tblGrid>$ftrGrid</w:tblGrid>$ftrHead$ftrVal$ftrClass</w:tbl>"
    $footerXml = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:ftr xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`">$footerTbl</w:ftr>"

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>
'@
    $relsRoot = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>
'@
    $imgRels = ''
    foreach ($im in $images) { $imgRels += "<Relationship Id=`"$($im.RelId)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"media/$($im.MediaName)`"/>" }
    $relsDoc = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<Relationships xmlns=`"http://schemas.openxmlformats.org/package/2006/relationships`"><Relationship Id=`"rId1`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles`" Target=`"styles.xml`"/><Relationship Id=`"rId2`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings`" Target=`"settings.xml`"/><Relationship Id=`"rId3`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer`" Target=`"footer1.xml`"/><Relationship Id=`"rId4`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering`" Target=`"numbering.xml`"/>$imgRels</Relationships>"
    $settingsXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:updateFields w:val="true"/></w:settings>
'@
    $stylesXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="sv-SE"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:spacing w:before="240" w:after="80"/></w:pPr><w:rPr><w:sz w:val="56"/><w:szCs w:val="56"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="6AA84F"/></w:pBdr></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="2"/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="9"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>
'@

    $numberingXml = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>
'@

    # ---- assemble + zip ----
    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("wr_" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $tmp '_rels') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $tmp 'word') -Force | Out-Null
    New-Item -ItemType Directory -Path (Join-Path $tmp 'word\_rels') -Force | Out-Null

    Set-Content -LiteralPath (Join-Path $tmp '[Content_Types].xml') -Value $contentTypes -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp '_rels\.rels') -Value $relsRoot -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\document.xml') -Value $documentXml -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\styles.xml') -Value $stylesXml -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\settings.xml') -Value $settingsXml -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\numbering.xml') -Value $numberingXml -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\footer1.xml') -Value $footerXml -Encoding UTF8
    Set-Content -LiteralPath (Join-Path $tmp 'word\_rels\document.xml.rels') -Value $relsDoc -Encoding UTF8

    if ($images.Count) {
        New-Item -ItemType Directory -Path (Join-Path $tmp 'word\media') -Force | Out-Null
        foreach ($im in $images) { Copy-Item -LiteralPath $im.Path -Destination (Join-Path $tmp "word\media\$($im.MediaName)") -Force }
    }


    $dir = Split-Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    if (Test-Path $Path) { Remove-Item -LiteralPath $Path -Force }
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tmp, $Path)
    Remove-Item -LiteralPath $tmp -Recurse -Force
    return $Path
}
