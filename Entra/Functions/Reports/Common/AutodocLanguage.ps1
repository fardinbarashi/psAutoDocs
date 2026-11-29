function Set-AdDocLanguage {
    <#
        Sets the language of the generated documents (Excel, maps, HTML) for this
        report run: sv = Swedish, anything else = English. Swedish text comes from
        Entra\Config\docText.sv.json:
          text      labels, headings and explanations
          values    values that are also translated inside data tables (Yes, Enabled ...)
          patterns  texts with names in them ("Source: ...", "Open the ... map")
        {n} in a key stands for a number. The documents are built in English and
        translated when they are written, so the builders stay the same.
    #>
    [CmdletBinding()]
    param([string]$Language = 'en')
    $script:AdLang = if ("$Language" -eq 'sv') { 'sv' } else { 'en' }
    # case-sensitive: "Sites", "sites" and "SITES" are translated separately
    $script:AdMemo = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::Ordinal)
    $script:AdMemoV = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::Ordinal)
    if ($script:AdLang -ne 'sv' -or $script:AdDict) { return }
    $root = $PSScriptRoot; foreach ($i in 1..3) { $root = Split-Path $root }      # Common -> Reports -> Functions -> Entra
    $file = Join-Path (Join-Path $root 'Config') 'docText.sv.json'
    try {
        $j = Get-Content -LiteralPath $file -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
        $text = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::Ordinal)
        $textCI = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        $values = [System.Collections.Generic.Dictionary[string, string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($p in $j.values.PSObject.Properties) { $values[$p.Name] = "$($p.Value)"; $text[$p.Name] = "$($p.Value)"; $textCI[$p.Name] = "$($p.Value)" }
        foreach ($p in $j.text.PSObject.Properties) { $text[$p.Name] = "$($p.Value)"; $textCI[$p.Name] = "$($p.Value)" }
        $pat = @(foreach ($p in @($j.patterns)) { , @([regex]::new("$($p[0])", 'Compiled'), "$($p[1])") })
        $script:AdDict = @{ Text = $text; TextCI = $textCI; Values = $values; Patterns = $pat }
    }
    catch {
        Write-Host "WARNING: The Swedish document text ($file) could not be read - the documents stay in English: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow
        $script:AdLang = 'en'
    }
}

$script:AdNumRx = [regex]::new('(?<![A-Za-z])[-+]?\d[\d,\.\s]*\d%?|(?<![A-Za-z])\d%?', 'Compiled')
$script:AdSepRx = [regex]::new('( · |  \|  )', 'Compiled')

function Copy-AdLangCase {
    <# Gives the translation the capital or small first letter of the source text. #>
    param([string]$Source, [string]$Target)
    # the {n} placeholders are not letters of the text
    $a = [regex]::Match(($Source -replace '\{n\}', '   '), '\p{L}'); $b = [regex]::Match(($Target -replace '\{n\}', '   '), '\p{L}')
    if (-not $a.Success -or -not $b.Success) { return $Target }
    $up = [char]::IsUpper($a.Value[0]); $isUp = [char]::IsUpper($b.Value[0])
    if ($up -eq $isUp) { return $Target }
    $c = if ($up) { $b.Value.ToUpperInvariant() } else { $b.Value.ToLowerInvariant() }
    $Target.Substring(0, $b.Index) + $c + $Target.Substring($b.Index + 1)
}

function Get-AdLangSegment {
    <# One text without separators; returns the translation or $null when none is known. #>
    param([string]$s)
    $d = $script:AdDict
    if ($d.Text.ContainsKey($s)) { return $d.Text[$s] }
    $ci = $null
    if ($d.TextCI.TryGetValue($s, [ref]$ci)) { if ($s -ceq $s.ToUpperInvariant()) { return $ci.ToUpperInvariant() } return (Copy-AdLangCase $s $ci) }
    $nums = $script:AdNumRx.Matches($s)
    if ($nums.Count) {
        $tpl = $script:AdNumRx.Replace($s, '{n}')
        $t = $null
        if ($d.Text.TryGetValue($tpl, [ref]$t) -or $d.TextCI.TryGetValue($tpl, [ref]$t)) {
            $t = Copy-AdLangCase $s $t
            if ($s -ceq $s.ToUpperInvariant() -and $tpl -cne $tpl.ToLowerInvariant()) { $t = $t.ToUpperInvariant() }
            $i = 0; $sbOut = [System.Text.StringBuilder]::new(); $pos = 0
            while (($k = $t.IndexOf('{n}', $pos)) -ge 0) {
                [void]$sbOut.Append($t.Substring($pos, $k - $pos))
                [void]$sbOut.Append($(if ($i -lt $nums.Count) { $nums[$i].Value } else { '' })); $i++
                $pos = $k + 3
            }
            [void]$sbOut.Append($t.Substring($pos))
            return $sbOut.ToString()
        }
    }
    foreach ($p in $d.Patterns) {
        $m = $p[0].Match($s)
        if (-not $m.Success) { continue }
        $r = $p[1]
        for ($g = $m.Groups.Count - 1; $g -ge 1; $g--) { $r = $r.Replace("`$$g", (ConvertTo-AdLang $m.Groups[$g].Value)) }
        return $r
    }
    $null
}

function Get-AdLangValue {
    <# A known value (case-insensitive, numbers as {n}); returns the translation or $null. #>
    param([string]$s)
    $d = $script:AdDict; $v = $null
    if ($d.Values.TryGetValue($s, [ref]$v)) { if ($s -ceq $s.ToLowerInvariant()) { return $v.ToLowerInvariant() } return $v }
    $nums = $script:AdNumRx.Matches($s)
    if (-not $nums.Count) { return $null }
    if (-not $d.Values.TryGetValue($script:AdNumRx.Replace($s, '{n}'), [ref]$v)) { return $null }
    $parts = $v -split '\{n\}'
    $sbOut = [System.Text.StringBuilder]::new($parts[0])
    for ($i = 1; $i -lt $parts.Count; $i++) { [void]$sbOut.Append($(if ($i - 1 -lt $nums.Count) { $nums[$i - 1].Value } else { '' })); [void]$sbOut.Append($parts[$i]) }
    $sbOut.ToString()
}

function ConvertTo-AdLang {
    <#
        Translates one text to the document language. -ValuesOnly translates only
        known values (Yes, Enabled ...), for cells in data tables, so names of
        objects are never changed. Texts that are not known stay as they are.
    #>
    param([string]$Text, [switch]$ValuesOnly)
    if ($script:AdLang -ne 'sv' -or -not $script:AdDict -or [string]::IsNullOrWhiteSpace($Text)) { return $Text }
    $memo = if ($ValuesOnly) { $script:AdMemoV } else { $script:AdMemo }
    if ($memo.ContainsKey($Text)) { return $memo[$Text] }
    $core = $Text.Trim()
    $result = $Text
    if ($core -match '[A-Za-z]') {
        $lead = $Text.Substring(0, $Text.Length - $Text.TrimStart().Length); $trail = $Text.Substring($Text.TrimEnd().Length)
        $v = $null
        if ($ValuesOnly) {
            $v = Get-AdLangValue $core
            if ($null -ne $v) { $result = "$lead$v$trail" }
            elseif ($script:AdSepRx.IsMatch($core)) {
                $parts = $script:AdSepRx.Split($core)
                $result = $lead + (($parts | ForEach-Object { if ($_ -match '^( · |  \|  )$') { $_ } else { $x = Get-AdLangValue $_.Trim(); if ($null -ne $x) { $_.Replace($_.Trim(), $x) } else { $_ } } }) -join '') + $trail
            }
        }
        else {
            # a text with separators (" · ", "  |  ") is translated part by part
            $whole = if ($script:AdSepRx.IsMatch($core)) { $null } else { Get-AdLangSegment $core }
            if ($null -ne $whole) { $result = "$lead$whole$trail" }
            elseif ($script:AdSepRx.IsMatch($core)) {
                $parts = $script:AdSepRx.Split($core)
                $out = foreach ($pt in $parts) { if ($pt -match '^( · |  \|  )$') { $pt } else { $x = Get-AdLangSegment $pt.Trim(); if ($null -ne $x) { $pt.Replace($pt.Trim(), $x) } else { $pt } } }
                $result = $lead + ($out -join '') + $trail
            }
        }
    }
    $memo[$Text] = $result
    $result
}

function Convert-AdSvgLang {
    <# Translates the text of an SVG map (<text> and <title> elements). #>
    param([string]$Svg)
    if ($script:AdLang -ne 'sv') { return $Svg }
    # the filter script of the maps and the default text it puts back (data-d)
    $Svg = $Svg.Replace("('Showing ' + shown + ' of ' + total + ' rows - click the same box again to show all')", "('Visar ' + shown + ' av ' + total + ' rader – klicka på samma ruta igen för att visa alla')")
    $Svg = [regex]::Replace($Svg, "data-d='([^']*)'", { param($m) $p = [System.Net.WebUtility]::HtmlDecode($m.Groups[1].Value); "data-d='" + [System.Security.SecurityElement]::Escape((ConvertTo-AdLang $p)) + "'" })
    [regex]::Replace($Svg, '(<(text|title)\b[^>]*>)([^<]*)(</\2>)', {
            param($m)
            $raw = $m.Groups[3].Value
            if (-not $raw.Trim()) { return $m.Value }
            $plain = [System.Net.WebUtility]::HtmlDecode($raw)
            $tr = ConvertTo-AdLang $plain
            if ($tr -ceq $plain) { return $m.Value }
            $m.Groups[1].Value + [System.Security.SecurityElement]::Escape($tr) + $m.Groups[4].Value
        })
}

function Convert-AdHtmlLang {
    <#
        Translates an HTML report: headings, labels, buttons and table headers;
        in table bodies only known values, so names stay as they are. Scripts,
        styles and the embedded maps (translated when they were saved) are left alone.
    #>
    param([string]$Html)
    if ($script:AdLang -ne 'sv') { return $Html }
    $node = {
        param($m, [bool]$valuesOnly)
        $raw = $m.Groups['t'].Value
        if (-not $raw.Trim()) { return $m.Value }
        $plain = [System.Net.WebUtility]::HtmlDecode($raw)
        $tr = if ($valuesOnly) { ConvertTo-AdLang $plain -ValuesOnly } else { ConvertTo-AdLang $plain }
        if ($tr -ceq $plain) { return $m.Value }
        $m.Value.Replace($raw, [System.Net.WebUtility]::HtmlEncode($tr))
    }
    $textRx = [regex]::new(">(?<t>[^<>]+)(?=<)|(?:placeholder|title)='(?<t>[^']*)'")
    $out = [regex]::Replace($Html, "(?s)<script\b.*?</script>|<style\b.*?</style>|<svg\b.*?</svg>|<tbody>.*?</tbody>|>(?<t>[^<>]+)(?=<)|(?:placeholder|title)='(?<t>[^']*)'", {
            param($m)
            $v = $m.Value
            if ($v.StartsWith('<tbody>')) { return $textRx.Replace($v, { param($x) & $node $x $true }) }
            if ($v.StartsWith('<')) { return $v }
            & $node $m $false
        })
    $out -replace '<html lang="en">', '<html lang="sv">'
}

function Convert-AdXlsxLang {
    <#
        Translates a workbook that has been written: sheet names, titles,
        headers and labels; in the data rows of tables only known values.
        Table columns are renamed together with their header cells, and the
        formulas, totals and links that refer to renamed columns or sheets are
        updated, so Excel opens the file without repairs.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)
    if ($script:AdLang -ne 'sv' -or -not (Test-Path -LiteralPath $Path)) { return }
    $pkg = $null
    try {
        $pkg = Open-ExcelPackage -Path $Path
        $wb = $pkg.Workbook
        # sheet names: "NN Title" keeps its number
        $sheetMap = [ordered]@{}; $used = @{}
        foreach ($ws in $wb.Worksheets) {
            $old = $ws.Name
            $new = if ($old -match '^(\d+ )(.+)$') { $Matches[1] + (ConvertTo-AdLang $Matches[2]) } else { ConvertTo-AdLang $old }
            $new = ($new -replace '[:\\/\?\*\[\]]', '').Trim()
            if ($new.Length -gt 31) { $new = $new.Substring(0, 31).Trim() }
            if (-not $new -or $used.ContainsKey($new.ToLowerInvariant())) { $new = $old }
            $used[$new.ToLowerInvariant()] = $true
            if ($new -cne $old) { $sheetMap[$old] = $new }
        }
        # formulas as written, read before anything is renamed: EPPlus turns table references
        # (tbl[Column]) into #REF! when a sheet is renamed, so they are written back afterwards
        $origFormula = @{}
        foreach ($ws in $wb.Worksheets) {
            if (-not $ws.Dimension) { continue }
            foreach ($cell in $ws.Cells) { if ($cell.Formula) { $origFormula["$($ws.Index)!$($cell.Address)"] = $cell.Formula } }
        }
        foreach ($k in @($sheetMap.Keys)) { $wb.Worksheets[$k].Name = $sheetMap[$k] }
        # table columns (the header cell follows the column name)
        $colMap = @{}
        $bodies = @{}
        foreach ($ws in $wb.Worksheets) {
            $bodies[$ws.Name] = @()
            foreach ($t in $ws.Tables) {
                $a = $t.Address
                $first = $a.Start.Row + $(if ($t.ShowHeader) { 1 } else { 0 }); $last = $a.End.Row - $(if ($t.ShowTotal) { 1 } else { 0 })
                $bodies[$ws.Name] += , @($first, $last, $a.Start.Column, $a.End.Column)
                $names = @{}
                foreach ($c in $t.Columns) { $names[$c.Name.ToLowerInvariant()] = $true }
                foreach ($c in $t.Columns) {
                    $old = $c.Name; $new = ConvertTo-AdLang $old
                    if ($new -ceq $old -or $names.ContainsKey($new.ToLowerInvariant())) { continue }
                    $c.Name = $new; $names[$new.ToLowerInvariant()] = $true
                    $ws.Cells[$a.Start.Row, ($a.Start.Column + $c.Position)].Value = $new
                    $colMap["[$old]"] = "[$new]"
                }
            }
        }
        $fixFormula = {
            param([string]$f)
            if (-not $f) { return $f }
            foreach ($k in $colMap.Keys) { $f = $f.Replace($k, $colMap[$k]) }
            foreach ($k in $sheetMap.Keys) { $f = $f.Replace("'$k'!", "'$($sheetMap[$k])'!") }
            $f
        }
        foreach ($ws in $wb.Worksheets) {
            $body = $bodies[$ws.Name]
            foreach ($t in $ws.Tables) { foreach ($c in $t.Columns) { if ($c.TotalsRowFormula) { $c.TotalsRowFormula = & $fixFormula $c.TotalsRowFormula }; if ($c.TotalsRowLabel) { $c.TotalsRowLabel = ConvertTo-AdLang $c.TotalsRowLabel } } }
            foreach ($cf in $ws.ConditionalFormatting) { try { if ($cf.Formula) { $cf.Formula = & $fixFormula $cf.Formula } } catch { Write-Host "  Conditional format not updated: $($_.Exception.Message)" -ForegroundColor DarkGray } }
            if (-not $ws.Dimension) { continue }
            foreach ($cell in $ws.Cells) {
                $fk = "$($ws.Index)!$($cell.Address)"
                if ($origFormula.ContainsKey($fk)) { $cell.Formula = & $fixFormula $origFormula[$fk]; continue }
                if ($cell.Formula) { $cell.Formula = & $fixFormula $cell.Formula; continue }
                if ($cell.Hyperlink -and $cell.Hyperlink.ReferenceAddress) {
                    $ra = & $fixFormula "$($cell.Hyperlink.ReferenceAddress)"
                    if ($ra -cne "$($cell.Hyperlink.ReferenceAddress)") { $cell.Hyperlink = New-Object OfficeOpenXml.ExcelHyperLink($ra, (ConvertTo-AdLang "$($cell.Value)")) }
                }
                $v = $cell.Value
                if ($v -isnot [string] -or -not $v) { continue }
                $r = $cell.Start.Row; $col = $cell.Start.Column
                $inBody = $false
                foreach ($b in $body) { if ($r -ge $b[0] -and $r -le $b[1] -and $col -ge $b[2] -and $col -le $b[3]) { $inBody = $true; break } }
                if ($v.StartsWith('=')) { continue }
                if (-not $inBody -and $sheetMap.Contains($v)) { $cell.Value = $sheetMap[$v]; continue }   # sheet titles and contents list
                if (-not $inBody -and $v.EndsWith(' →') -and $sheetMap.Contains($v.Substring(0, $v.Length - 2))) { $cell.Value = $sheetMap[$v.Substring(0, $v.Length - 2)] + ' →'; continue }
                $tr = if ($inBody) { ConvertTo-AdLang $v -ValuesOnly } else { ConvertTo-AdLang $v }
                if ($tr -cne $v) { $cell.Value = $tr }
            }
        }
        Close-ExcelPackage $pkg
        $pkg = $null
    }
    catch {
        if ($pkg) { try { Close-ExcelPackage $pkg -NoSave } catch { Write-Host "  The workbook could not be closed: $($_.Exception.Message)" -ForegroundColor DarkGray } }
        Write-Host "WARNING: The workbook could not be translated, it stays in English: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow
    }
}
