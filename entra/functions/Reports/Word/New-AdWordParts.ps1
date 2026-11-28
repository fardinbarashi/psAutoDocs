# Autodoc v1.0
<#
    Shared OOXML parts for the Word documents (system documentation and the
    Rekommendation file): the cover page and rows of KPI tiles, in the same
    look as the SVG maps and the Excel workbooks.
#>

function ConvertTo-AdWordXml([string]$s) { if ($null -eq $s) { return '' }; $s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' }

function New-AdWordRun([string]$Text, [int]$Size = 0, [string]$Color = '', [switch]$Bold, [int]$Spacing = 0) {
    $rpr = ''
    if ($Bold) { $rpr += '<w:b/>' }
    if ($Color) { $rpr += "<w:color w:val='$Color'/>" }
    if ($Spacing) { $rpr += "<w:spacing w:val='$Spacing'/>" }
    if ($Size) { $rpr += "<w:sz w:val='$Size'/><w:szCs w:val='$Size'/>" }
    "<w:r>$(if ($rpr) { "<w:rPr>$rpr</w:rPr>" })<w:t xml:space='preserve'>$(ConvertTo-AdWordXml $Text)</w:t></w:r>"
}

function New-AdWordPara([string]$Runs, [string]$Align = '', [int]$After = -1, [string]$BottomRule = '') {
    $ppr = ''
    if ($BottomRule) { $ppr += "<w:pBdr><w:bottom w:val='single' w:sz='12' w:space='6' w:color='$BottomRule'/></w:pBdr>" }
    if ($After -ge 0) { $ppr += "<w:spacing w:before='0' w:after='$After'/>" }
    if ($Align) { $ppr += "<w:jc w:val='$Align'/>" }
    "<w:p>$(if ($ppr) { "<w:pPr>$ppr</w:pPr>" })$Runs</w:p>"
}

function New-AdWordTiles {
    <#
        One row of tiles: each tile has a coloured top line, a label, a big
        value and a small note. $Tiles: @(@{ L = label; V = value; S = note; C = accent hex; VC = value colour }, ...)
    #>
    param($Tiles, [int]$Width = 9070, [switch]$ValueFirst)
    $n = [math]::Max(1, @($Tiles).Count); $w = [int]($Width / $n)
    $grid = (1..$n | ForEach-Object { "<w:gridCol w:w='$w'/>" }) -join ''
    $tcs = ''
    foreach ($t in $Tiles) {
        $acc = if ($t.C) { $t.C } else { '0F6CBD' }
        $lab = New-AdWordPara (New-AdWordRun "$($t.L)" 17 '5B6472') -After 0
        $val = New-AdWordPara (New-AdWordRun "$($t.V)" 40 $(if ($t.VC) { $t.VC } else { '1B1F24' }) -Bold) -After 0
        $sub = if ("$($t.S)") { New-AdWordPara (New-AdWordRun "$($t.S)" 16 '5B6472') -After 0 } else { '' }
        $body = if ($ValueFirst) { $val + $lab + $sub } else { $lab + $val + $sub }
        $tcs += "<w:tc><w:tcPr><w:tcW w:w='$w' w:type='dxa'/><w:tcBorders><w:top w:val='single' w:sz='18' w:color='$acc'/><w:left w:val='single' w:sz='24' w:color='FFFFFF'/><w:right w:val='single' w:sz='24' w:color='FFFFFF'/></w:tcBorders><w:shd w:val='clear' w:color='auto' w:fill='F4F6F9'/><w:tcMar><w:top w:w='110' w:type='dxa'/><w:left w:w='160' w:type='dxa'/><w:bottom w:w='110' w:type='dxa'/></w:tcMar></w:tcPr>$body</w:tc>"
    }
    "<w:tbl><w:tblPr><w:tblW w:w='$($w * $n)' w:type='dxa'/><w:tblLayout w:type='fixed'/><w:tblBorders><w:top w:val='nil'/><w:left w:val='nil'/><w:bottom w:val='nil'/><w:right w:val='nil'/><w:insideH w:val='nil'/><w:insideV w:val='nil'/></w:tblBorders></w:tblPr><w:tblGrid>$grid</w:tblGrid><w:tr>$tcs</w:tr></w:tbl>"
}

function New-AdWordFactTable {
    <# Label / value pairs in two columns per row (four cells), light lines between rows. #>
    param($Pairs, [int]$Width = 9070)
    $w = [int]($Width / 4)
    $grid = (1..4 | ForEach-Object { "<w:gridCol w:w='$w'/>" }) -join ''
    $trs = ''
    for ($i = 0; $i -lt @($Pairs).Count; $i += 2) {
        $tcs = ''
        foreach ($p in @($Pairs[$i], $(if ($i + 1 -lt @($Pairs).Count) { $Pairs[$i + 1] } else { $null }))) {
            $l = if ($p) { "$($p[0])" } else { '' }; $v = if ($p) { "$($p[1])" } else { '' }
            $tcs += "<w:tc><w:tcPr><w:tcW w:w='$w' w:type='dxa'/></w:tcPr>$(New-AdWordPara (New-AdWordRun $l 19 '5B6472') -After 0)</w:tc>"
            $tcs += "<w:tc><w:tcPr><w:tcW w:w='$w' w:type='dxa'/></w:tcPr>$(New-AdWordPara (New-AdWordRun $v 19 '1B1F24' -Bold) -Align 'right' -After 0)</w:tc>"
        }
        $trs += "<w:tr><w:trPr><w:trHeight w:val='380'/></w:trPr>$tcs</w:tr>"
    }
    "<w:tbl><w:tblPr><w:tblW w:w='$($w * 4)' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='E1E6EC'/><w:left w:val='nil'/><w:bottom w:val='single' w:sz='4' w:color='E1E6EC'/><w:right w:val='nil'/><w:insideH w:val='single' w:sz='4' w:color='E1E6EC'/><w:insideV w:val='nil'/></w:tblBorders><w:tblCellMar><w:left w:w='80' w:type='dxa'/><w:right w:w='160' w:type='dxa'/></w:tblCellMar></w:tblPr><w:tblGrid>$grid</w:tblGrid>$trs</w:tbl>"
}

function New-AdWordCover {
    <#
        The cover page: eyebrow and consultant logo on top, the tenant name,
        two subtitle lines, a rule in the accent colour, the metadata table,
        "at a glance" tiles, the customer logo and a small footer line.
        Logos are passed as ready <w:drawing> runs (or '' for a placeholder).
    #>
    param(
        [string]$Eyebrow, [string]$Accent = '0F6CBD', [string]$Title, [string]$Sub1, [string]$Sub2,
        $Meta, [string]$BriefTitle, $Brief,
        [string]$ConsultantDrawing = '', [string]$ConsultantText = '', [string]$CustomerDrawing = '', [string]$CustomerText = '',
        [string[]]$FootLines = @()
    )
    $sb = [System.Text.StringBuilder]::new()
    $noB = "<w:tblBorders><w:top w:val='nil'/><w:left w:val='nil'/><w:bottom w:val='nil'/><w:right w:val='nil'/><w:insideH w:val='nil'/><w:insideV w:val='nil'/></w:tblBorders>"
    $logo = if ($ConsultantDrawing) { "<w:r>$ConsultantDrawing</w:r>" } else { New-AdWordRun $ConsultantText 18 '9AA5B1' }
    [void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w='9070' w:type='dxa'/>$noB</w:tblPr><w:tblGrid><w:gridCol w:w='5070'/><w:gridCol w:w='4000'/></w:tblGrid><w:tr>")
    [void]$sb.Append("<w:tc><w:tcPr><w:tcW w:w='5070' w:type='dxa'/><w:vAlign w:val='center'/></w:tcPr>$(New-AdWordPara (New-AdWordRun $Eyebrow.ToUpperInvariant() 19 $Accent -Bold -Spacing 30) -After 0)</w:tc>")
    [void]$sb.Append("<w:tc><w:tcPr><w:tcW w:w='4000' w:type='dxa'/><w:vAlign w:val='center'/></w:tcPr>$(New-AdWordPara $logo -Align 'right' -After 0)</w:tc></w:tr></w:tbl>")
    1..4 | ForEach-Object { [void]$sb.Append((New-AdWordPara '')) }
    [void]$sb.Append((New-AdWordPara (New-AdWordRun $Title 64 '0B2545' -Bold) -After 60))
    if ($Sub1) { [void]$sb.Append((New-AdWordPara (New-AdWordRun $Sub1 34 $Accent) -After 40)) }
    if ($Sub2) { [void]$sb.Append((New-AdWordPara (New-AdWordRun $Sub2 22 '5B6472') -After 120 -BottomRule $Accent)) }
    [void]$sb.Append((New-AdWordPara ''))
    # metadata
    $trs = ''
    foreach ($m in $Meta) {
        $trs += "<w:tr><w:trPr><w:trHeight w:val='360'/></w:trPr><w:tc><w:tcPr><w:tcW w:w='2400' w:type='dxa'/></w:tcPr>$(New-AdWordPara (New-AdWordRun "$($m[0])" 19 '5B6472') -After 0)</w:tc><w:tc><w:tcPr><w:tcW w:w='6670' w:type='dxa'/></w:tcPr>$(New-AdWordPara (New-AdWordRun "$($m[1])" 19 '1B1F24' -Bold) -After 0)</w:tc></w:tr>"
    }
    [void]$sb.Append("<w:tbl><w:tblPr><w:tblW w:w='9070' w:type='dxa'/><w:tblBorders><w:top w:val='nil'/><w:left w:val='nil'/><w:bottom w:val='single' w:sz='4' w:color='E1E6EC'/><w:right w:val='nil'/><w:insideH w:val='single' w:sz='4' w:color='E1E6EC'/><w:insideV w:val='nil'/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w='2400'/><w:gridCol w:w='6670'/></w:tblGrid>$trs</w:tbl>")
    [void]$sb.Append((New-AdWordPara ''))
    if ($Brief) {
        [void]$sb.Append((New-AdWordPara (New-AdWordRun $BriefTitle 20 '0B2545' -Bold) -After 80))
        [void]$sb.Append((New-AdWordTiles -Tiles $Brief -ValueFirst))
    }
    1..2 | ForEach-Object { [void]$sb.Append((New-AdWordPara '')) }
    if ($CustomerDrawing) { [void]$sb.Append((New-AdWordPara "<w:r>$CustomerDrawing</w:r>" -Align 'left')) }
    elseif ($CustomerText) { [void]$sb.Append((New-AdWordPara (New-AdWordRun $CustomerText 18 '9AA5B1'))) }
    foreach ($fl in $FootLines) { [void]$sb.Append((New-AdWordPara (New-AdWordRun $fl 16 '5B6472') -After 0)) }
    [void]$sb.Append("<w:p><w:r><w:br w:type='page'/></w:r></w:p>")
    $sb.ToString()
}
