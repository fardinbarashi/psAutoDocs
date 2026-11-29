<#
    Shared styling for the Excel workbooks (KPI workbook and the raw data
    workbooks): title block, KPI cells, Excel tables with a navy header, total
    rows, data bars, status colours and "back to" links. Works on the EPPlus
    objects that ImportExcel loads (EPPlus 4.5 API).
#>

function Get-AdXlColor([string]$Hex) {
    if (-not $script:AdXlDrawing) { try { Add-Type -AssemblyName System.Drawing -ErrorAction Stop } catch { }; $script:AdXlDrawing = $true }
    [System.Drawing.ColorTranslator]::FromHtml($Hex)
}

function Set-AdXlStyle {
    param($Range, [switch]$Bold, [double]$Size = 0, [string]$Color = '', [string]$Fill = '', [string]$Format = '', [string]$HAlign = '', [switch]$Wrap, [switch]$Italic, [switch]$Underline)
    if ($Bold) { $Range.Style.Font.Bold = $true }
    if ($Italic) { $Range.Style.Font.Italic = $true }
    if ($Underline) { $Range.Style.Font.UnderLine = $true }
    if ($Size -gt 0) { $Range.Style.Font.Size = $Size }
    if ($Color) { $Range.Style.Font.Color.SetColor((Get-AdXlColor $Color)) }
    if ($Fill) { $Range.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid; $Range.Style.Fill.BackgroundColor.SetColor((Get-AdXlColor $Fill)) }
    if ($Format) { $Range.Style.Numberformat.Format = $Format }
    if ($HAlign) { $Range.Style.HorizontalAlignment = [OfficeOpenXml.Style.ExcelHorizontalAlignment]::$HAlign }
    if ($Wrap) { $Range.Style.WrapText = $true }
}

function Set-AdXlLink {
    <# Internal link to another sheet (or a cell of it). #>
    param($Ws, [string]$Address, [string]$Sheet, [string]$Text, [string]$Target = 'A1')
    $c = $Ws.Cells[$Address]
    $c.Hyperlink = New-Object OfficeOpenXml.ExcelHyperLink("'$Sheet'!$Target", $Text)
    $c.Value = $Text
    Set-AdXlStyle $c -Color '#0F6CBD' -Underline
}

function Add-AdXlTitle {
    <#
        Rows 1-3: title, subtitle and (except on the start sheet) a link back.
        The navy band spans $Columns columns.
    #>
    param($Ws, [string]$Title, [string]$Sub, [string]$BackSheet = 'Dashboard', [string]$BackText = '← Back to dashboard', [int]$Columns = 10, [string]$Accent = '')
    $last = [OfficeOpenXml.ExcelCellAddress]::new(1, $Columns).Address
    $band = $Ws.Cells["A1:$last"]
    Set-AdXlStyle $band -Fill '#0B2545'
    $Ws.Cells['A1'].Value = $Title
    Set-AdXlStyle $Ws.Cells['A1'] -Bold -Size 18 -Color '#FFFFFF'
    $Ws.Row(1).Height = 34
    if ($Accent) {
        $ab = $Ws.Cells["A1:$last"].Style.Border.Bottom
        $ab.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick; $ab.Color.SetColor((Get-AdXlColor $Accent))
    }
    $Ws.Cells['A2'].Value = $Sub
    Set-AdXlStyle $Ws.Cells['A2'] -Color '#5B6472' -Size 10
    if ($BackSheet) { Set-AdXlLink -Ws $Ws -Address 'A3' -Sheet $BackSheet -Text $BackText }
    $Ws.View.ShowGridLines = $false
}

function Add-AdXlKpis {
    <#
        KPI cells in a row: each card is $Span columns wide and three rows high
        (label, value, note) with a coloured top line.
        $Items: @(@{ L = label; V = value; S = note; C = accent; VC = value colour }, ...)
    #>
    param($Ws, [int]$Row, [int]$Col, $Items, [int]$Span = 2, [switch]$Gap)
    $c = $Col
    foreach ($it in $Items) {
        $sp = if ($it.Span) { [int]$it.Span } else { $Span }
        $r1 = $Ws.Cells[$Row, $c, ($Row + 2), ($c + $sp - 1)]
        Set-AdXlStyle $r1 -Fill '#F4F6F9'
        $top = $Ws.Cells[$Row, $c, $Row, ($c + $sp - 1)].Style.Border.Top
        $top.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thick
        $top.Color.SetColor((Get-AdXlColor $(if ($it.C) { $it.C } else { '#0F6CBD' })))
        $Ws.Cells[$Row, $c].Value = "$($it.L)"
        Set-AdXlStyle $Ws.Cells[$Row, $c] -Color '#5B6472' -Size 9
        $Ws.Cells[($Row + 1), $c].Value = $it.V
        Set-AdXlStyle $Ws.Cells[($Row + 1), $c] -Bold -Size 18 -Color $(if ($it.VC) { $it.VC } else { '#1B1F24' }) -HAlign Left
        if ($it.F) { $Ws.Cells[($Row + 1), $c].Style.Numberformat.Format = $it.F }
        $Ws.Cells[($Row + 2), $c].Value = "$($it.S)"
        Set-AdXlStyle $Ws.Cells[($Row + 2), $c] -Color '#5B6472' -Size 9
        $c += $sp + $(if ($Gap) { 1 } else { 0 })
    }
    $Ws.Row($Row + 1).Height = 26
}

function Add-AdXlTable {
    <#
        Writes $Headers and $Data (rows as object[]) from ($Row, $Col) and turns
        them into an Excel table with a navy header row. $Formats: column
        index (1-based within the table) -> number format. $Sum: column
        indexes that get a SUBTOTAL in a total row. Returns the table.
    #>
    param($Ws, [int]$Row, [int]$Col, [string[]]$Headers, $Data, [string]$Name, [hashtable]$Formats = @{}, [int[]]$Sum = @(), [string]$TotalLabel = 'Total', [hashtable]$TotalFormula = @{})
    for ($i = 0; $i -lt $Headers.Count; $i++) { $Ws.Cells[$Row, ($Col + $i)].Value = $Headers[$i] }
    $list = [System.Collections.Generic.List[object[]]]::new()
    $arr = @($Data)
    # a single row that PowerShell unrolled into its cells
    if ($arr.Count -gt 0 -and -not ($arr[0] -is [array])) { $arr = @(, $arr) }
    foreach ($d in $arr) { $list.Add([object[]]@($d)) }
    if ($list.Count -eq 0) { $list.Add([object[]]@(@('') * $Headers.Count)) }
    [void]$Ws.Cells[($Row + 1), $Col].LoadFromArrays($list)
    $lastRow = $Row + $list.Count; $lastCol = $Col + $Headers.Count - 1
    # range in its own variable: Windows PowerShell 5.1 cannot parse a multi-index inside a method call
    $tblRange = $Ws.Cells[$Row, $Col, $lastRow, $lastCol]
    $tbl = $Ws.Tables.Add($tblRange, $Name)
    $tbl.TableStyle = [OfficeOpenXml.Table.TableStyles]::Light1
    $tbl.ShowFilter = $true
    $hdr = $Ws.Cells[$Row, $Col, $Row, $lastCol]
    Set-AdXlStyle $hdr -Bold -Color '#FFFFFF' -Fill '#0B2545'
    foreach ($k in $Formats.Keys) { $Ws.Cells[($Row + 1), ($Col + $k - 1), ($lastRow + 1), ($Col + $k - 1)].Style.Numberformat.Format = $Formats[$k] }
    if ($Sum.Count -or $TotalFormula.Count) {
        $tbl.ShowTotal = $true
        $tbl.Columns[0].TotalsRowLabel = $TotalLabel
        foreach ($s in $Sum) { $tbl.Columns[$s - 1].TotalsRowFunction = [OfficeOpenXml.Table.RowFunctions]::Sum }
        foreach ($k in $TotalFormula.Keys) { $tbl.Columns[$k - 1].TotalsRowFormula = $TotalFormula[$k] }
        Set-AdXlStyle $Ws.Cells[($lastRow + 1), $Col, ($lastRow + 1), $lastCol] -Bold -Fill '#E9EDF2'
    }
    $tbl
}

function Add-AdXlDataBar {
    param($Ws, [string]$Address, [string]$Color = '#0F6CBD')
    [void]$Ws.ConditionalFormatting.AddDatabar($Ws.Cells[$Address], (Get-AdXlColor $Color))
}

function Add-AdXlRule {
    <# Conditional format with a formula, e.g. '$G6="Yes"', for font and fill colour. #>
    param($Ws, [string]$Address, [string]$Formula, [string]$Color = '', [string]$Fill = '', [switch]$Bold)
    $cf = $Ws.ConditionalFormatting.AddExpression($Ws.Cells[$Address])
    $cf.Formula = $Formula
    if ($Color) { $cf.Style.Font.Color.Color = (Get-AdXlColor $Color) }
    if ($Bold) { $cf.Style.Font.Bold = $true }
    if ($Fill) { $cf.Style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid; $cf.Style.Fill.BackgroundColor.Color = (Get-AdXlColor $Fill) }
}

function Add-AdXlColorScale {
    param($Ws, [string]$Address)
    $cs = $Ws.ConditionalFormatting.AddTwoColorScale($Ws.Cells[$Address])
    $cs.LowValue.Color = (Get-AdXlColor '#EAF2FB')
    $cs.HighValue.Color = (Get-AdXlColor '#3F8AD1')
}

function Set-AdXlWidths {
    param($Ws, [double[]]$Widths)
    for ($i = 0; $i -lt $Widths.Count; $i++) { if ($Widths[$i] -gt 0) { $Ws.Column($i + 1).Width = $Widths[$i] } }
}

function Add-AdXlSection {
    param($Ws, [string]$Address, [string]$Text, [string]$Note = '')
    $Ws.Cells[$Address].Value = $Text
    Set-AdXlStyle $Ws.Cells[$Address] -Bold -Size 12 -Color '#1B1F24'
    if ($Note) {
        $a = [OfficeOpenXml.ExcelCellAddress]::new($Address)
        $Ws.Cells[($a.Row + 1), $a.Column].Value = $Note
        Set-AdXlStyle $Ws.Cells[($a.Row + 1), $a.Column] -Color '#5B6472' -Size 9
    }
}

function Read-AdKpiTables {
    <#
        Reads every table of a KPI workbook as the text Excel shows (formulas
        calculated, number formats applied), so another document can show
        exactly the same data. Returns an ordered dictionary: sheet number
        ("01") -> @{ Sheet; Tables = @(@{ Name; Caption; Rows; Widths; HasTotal }) }.
        Rows[0] is the header row. Hidden columns are left out.
    #>
    param([Parameter(Mandatory)][string]$Path)
    $out = [ordered]@{}
    $pkg = Open-ExcelPackage -Path $Path
    try {
        # EPPlus cannot calculate table references (tbl[Column]): turn them into plain ranges first
        # (only in memory - the workbook is not saved)
        $ranges = @{}
        foreach ($ws in $pkg.Workbook.Worksheets) {
            foreach ($t in $ws.Tables) {
                $a = $t.Address
                $first = $a.Start.Row + $(if ($t.ShowHeader) { 1 } else { 0 }); $last = $a.End.Row - $(if ($t.ShowTotal) { 1 } else { 0 })
                foreach ($c in $t.Columns) {
                    $col = [OfficeOpenXml.ExcelCellAddress]::new(1, $a.Start.Column + $c.Position).Address -replace '\d', ''
                    $ranges["$($t.Name)[$($c.Name)]".ToLowerInvariant()] = "'$($ws.Name)'!`$$col`$$($first):`$$col`$$last"
                }
            }
        }
        $rx = [regex]'([A-Za-z_][\w\.]*)\[([^\[\]]+)\]'
        foreach ($ws in $pkg.Workbook.Worksheets) {
            if (-not $ws.Dimension) { continue }
            foreach ($cell in $ws.Cells) {
                $f = $cell.Formula
                if (-not $f -or $f -notlike '*[[]*') { continue }
                $cell.Formula = $rx.Replace($f, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $k = $m.Value.ToLowerInvariant(); if ($ranges.ContainsKey($k)) { $ranges[$k] } else { $m.Value } })
            }
        }
        # totals rows live in the table definition, not in the cells: put them in the cells
        $fn = @{ 'Sum' = 109; 'Count' = 103; 'Average' = 101; 'Min' = 105; 'Max' = 104; 'CountNums' = 102; 'StdDev' = 107; 'Var' = 110 }
        foreach ($ws in $pkg.Workbook.Worksheets) {
            foreach ($t in $ws.Tables) {
                if (-not $t.ShowTotal) { continue }
                $a = $t.Address; $tr = $a.End.Row; $first = $a.Start.Row + $(if ($t.ShowHeader) { 1 } else { 0 })
                foreach ($c in $t.Columns) {
                    $cell = $ws.Cells[$tr, ($a.Start.Column + $c.Position)]
                    if ($c.TotalsRowLabel) { $cell.Value = $c.TotalsRowLabel; continue }
                    $f = ''
                    if ($c.TotalsRowFormula) { $f = $c.TotalsRowFormula }
                    elseif ("$($c.TotalsRowFunction)" -ne 'None' -and $fn.ContainsKey("$($c.TotalsRowFunction)")) { $f = "SUBTOTAL($($fn["$($c.TotalsRowFunction)"]),$($t.Name)[$($c.Name)])" }
                    if (-not $f) { continue }
                    $cell.Formula = $rx.Replace($f, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $k = $m.Value.ToLowerInvariant(); if ($ranges.ContainsKey($k)) { $ranges[$k] } else { $m.Value } })
                    if (-not $cell.Style.Numberformat.Format -or $cell.Style.Numberformat.Format -eq 'General') { $cell.Style.Numberformat.Format = $ws.Cells[$first, ($a.Start.Column + $c.Position)].Style.Numberformat.Format }
                }
            }
        }
        try { [OfficeOpenXml.CalculationExtension]::Calculate($pkg.Workbook) } catch { Write-Verbose "KPI workbook calculation: $($_.Exception.Message)" }
        foreach ($ws in $pkg.Workbook.Worksheets) {
            if ($ws.Name -notmatch '^(\d+) ') { continue }
            $num = $Matches[1]
            $tabs = [System.Collections.Generic.List[object]]::new()
            foreach ($t in $ws.Tables) {
                $a = $t.Address
                $r1 = $a.Start.Row; $r2 = $a.End.Row; $c1 = $a.Start.Column; $c2 = $a.End.Column
                $cols = @($c1..$c2 | Where-Object { -not $ws.Column($_).Hidden })
                if (-not $cols.Count) { continue }
                $rows = [System.Collections.Generic.List[object]]::new()
                for ($r = $r1; $r -le $r2; $r++) { $rows.Add([object[]]@($cols | ForEach-Object { "$($ws.Cells[$r, $_].Text)" })) }
                $cap = ''
                for ($r = $r1 - 1; $r -ge [math]::Max(1, $r1 - 3); $r--) {
                    $cell = $ws.Cells[$r, $c1]; $v = "$($cell.Text)"
                    if ($v -and $cell.Style.Font.Bold -and -not $v.StartsWith([string][char]0x2190) -and $v -notmatch '^[\d\s,.%]+$') { $cap = $v; break }
                }
                $widths = @($cols | ForEach-Object { $w = $ws.Column($_).Width; if ($w -le 0) { 10 } else { $w } })
                $tabs.Add(@{ Name = $t.Name; Caption = $cap; Rows = $rows; Widths = $widths; HasTotal = [bool]$t.ShowTotal })
            }
            $out[$num] = @{ Sheet = $ws.Name; Tables = $tabs }
        }
    }
    finally { Close-ExcelPackage $pkg -NoSave }
    $out
}
