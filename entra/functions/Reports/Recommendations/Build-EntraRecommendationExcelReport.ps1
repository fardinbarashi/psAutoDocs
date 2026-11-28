# Autodoc v1.0
function Build-EntraRecommendationExcelReport {
    <#
        The Rekommendation workbook. Same content as the Word file, with every
        affected object listed and columns the customer fills in:
          Sammanfattning     headline figures, recommendations per area and
                             severity, links
          Rekommendationer   one row per recommendation with Status (list),
                             Ansvarig and Klart; the row turns green when Klar
          Berörda objekt     one row per object behind each recommendation
          Manuella kontroller settings Graph cannot read
        Input is the object from Get-RecommendationData.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Path,
        [string]$SourceFolder
    )

    try { Import-Module ImportExcel -ErrorAction Stop } catch { throw "ImportExcel is required: $($_.Exception.Message)" }
    $cfg = $Data.Config
    $lang = $Data.Language
    function TX($k) { $e = $cfg.Text[$k]; if ($e -and "$($e[$lang])") { "$($e[$lang])" } elseif ($e) { "$($e['en'])" } else { $k } }
    function SevName($s) { TX "Sev_$s" }
    $sevStyle = @{ CRITICAL = @('#FFFFFF', '#7A1B21'); HIGH = @('#FFFFFF', '#A4262C'); MEDIUM = @('#7A4A0E', '#F7E1C8'); INFO = @('#1B1F24', '#E9EDF2') }
    $sevBar = @{ CRITICAL = '#7A1B21'; HIGH = '#A4262C'; MEDIUM = '#D9822B'; INFO = '#9AA5B1' }

    $dir = Split-Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    if (Test-Path $Path) { Remove-Item -LiteralPath $Path -Force }

    $impr = @($Data.Improvements)
    $title = if ("$($Data.Title)") { "$($Data.Title)" } else { TX 'FileName' }
    $customer = if ($Data.Tenant -and "$($Data.Tenant.TenantName)") { "$($Data.Tenant.TenantName)" } else { '' }
    $exportName = if ($SourceFolder) { Split-Path $SourceFolder -Leaf } else { '' }
    $sheetSum = TX 'Sheet_Summary'; $sheetList = TX 'Sheet_Proposals'; $sheetObj = TX 'Sheet_Objects'
    $sheetMan = TX 'Sheet_Manual'
    $orange = '#D9822B'

    $pkg = New-Object OfficeOpenXml.ExcelPackage
    $pkg.Workbook.Properties.Title = $title
    $wsSum = $pkg.Workbook.Worksheets.Add($sheetSum)
    $wsSum.TabColor = Get-AdXlColor $orange

    # ---------- Rekommendationer ----------
    $ws = $pkg.Workbook.Worksheets.Add($sheetList)
    $ws.TabColor = Get-AdXlColor $orange
    Add-AdXlTitle $ws (TX 'Sheet_Proposals') ((TX 'List_Sub') -f $impr.Count) -BackSheet $sheetSum -BackText (TX 'Back_Summary') -Columns 11 -Accent $orange
    $st = @((TX 'Status_NotStarted'), (TX 'Status_InProgress'), (TX 'Status_Done'), (TX 'Status_Accepted'))
    $rows = foreach ($p in $impr) {
        , @((SevName $p.Severity), "$($p.AreaName)", "$($p.Title)", $(if ($p.Count) { [int]$p.Count } else { $null }), $st[0], '', $null, "$($p.Reference)", "$($p.Finding)", "$($p.Recommendation)", "$($p.Id)")
    }
    $hdr = @((TX 'Severity'), (TX 'Area'), (TX 'Proposal'), (TX 'Count'), (TX 'Col_Status'), (TX 'Col_Owner'), (TX 'Col_Done'), (TX 'Col_Link'), (TX 'Card_Finding'), (TX 'Recommendation'), 'Id')
    [void](Add-AdXlTable $ws 5 1 $hdr @($rows) 'tblRecommendations' @{ 4 = '#,##0'; 7 = 'yyyy-mm-dd' })
    $last = 5 + [math]::Max(1, @($rows).Count)
    # severity colour, status list, done date, links
    for ($r = 6; $r -le $last; $r++) {
        $p = $impr[$r - 6]
        if ($p -and $sevStyle[$p.Severity]) { Set-AdXlStyle $ws.Cells[$r, 1] -Bold -Color $sevStyle[$p.Severity][0] -Fill $sevStyle[$p.Severity][1] }
        if ($p -and "$($p.Reference)" -match '^https?://') {
            $ws.Cells[$r, 8].Hyperlink = [System.Uri]::new("$($p.Reference)")
            $ws.Cells[$r, 8].Value = 'Learn ↗'
            Set-AdXlStyle $ws.Cells[$r, 8] -Color '#0F6CBD' -Underline
        }
    }
    $dv = $ws.DataValidations.AddListValidation("E6:E$last")
    foreach ($s in $st) { $dv.Formula.Values.Add($s) }
    $dv.ShowErrorMessage = $true
    $dd = $ws.DataValidations.AddDateTimeValidation("G6:G$last")
    $dd.Operator = [OfficeOpenXml.DataValidation.ExcelDataValidationOperator]::greaterThan
    $dd.Formula.Value = [datetime]'2000-01-01'
    Set-AdXlStyle $ws.Cells["E6:G$last"] -Fill '#FFFDF7'
    Add-AdXlRule $ws "B6:K$last" "`$E6=`"$($st[2])`"" '#14532D' '#E3F1E8'
    Add-AdXlRule $ws "B6:K$last" "`$E6=`"$($st[3])`"" '#5B6472' '#F0F2F5'
    $ws.Cells["I6:J$last"].Style.WrapText = $true
    $ws.Cells["A6:K$last"].Style.VerticalAlignment = [OfficeOpenXml.Style.ExcelVerticalAlignment]::Top
    Set-AdXlWidths $ws @(11, 22, 52, 9, 16, 18, 12, 10, 60, 60, 30)
    for ($i = 9; $i -le 11; $i++) { $ws.Column($i).OutlineLevel = 1 }
    $ws.Cells['A4'].Value = TX 'List_Note'
    Set-AdXlStyle $ws.Cells['A4'] -Color '#5B6472' -Size 9
    $ws.View.FreezePanes(6, 4)

    # ---------- Berörda objekt ----------
    $objRows = foreach ($p in $impr) { foreach ($o in @($p.Objects)) { if ($o) { , @((SevName $p.Severity), "$($p.AreaName)", "$($p.Title)", "$($o.Name)", "$($o.Detail)") } } }
    if (@($objRows).Count) {
        $ws = $pkg.Workbook.Worksheets.Add($sheetObj)
        $ws.TabColor = Get-AdXlColor $orange
        Add-AdXlTitle $ws $sheetObj (TX 'Objects_Sub') -BackSheet $sheetSum -BackText (TX 'Back_Summary') -Columns 5 -Accent $orange
        [void](Add-AdXlTable $ws 5 1 @((TX 'Severity'), (TX 'Area'), (TX 'Proposal'), (TX 'Object'), (TX 'Detail')) @($objRows) 'tblObjects')
        $lastO = 5 + @($objRows).Count
        foreach ($s in $sevStyle.Keys) { Add-AdXlRule $ws "A6:A$lastO" "`$A6=`"$(SevName $s)`"" $sevStyle[$s][0] $sevStyle[$s][1] -Bold }
        Set-AdXlWidths $ws @(11, 22, 52, 40, 60)
        $ws.View.FreezePanes(6, 1)
    }

    # ---------- Manuella kontroller ----------
    $man = @($Data.ManualChecks | Where-Object { $_ })
    if ($man.Count) {
        $ws = $pkg.Workbook.Worksheets.Add($sheetMan)
        $ws.TabColor = Get-AdXlColor '#5B6472'
        Add-AdXlTitle $ws $sheetMan (TX 'Manual_Sub') -BackSheet $sheetSum -BackText (TX 'Back_Summary') -Columns 5
        $mr = foreach ($m in $man) { , @("$($m.Title)", "$($m.Why)", "$($m.Where)", $st[0], '') }
        [void](Add-AdXlTable $ws 5 1 @((TX 'Proposal'), (TX 'Why'), (TX 'Where'), (TX 'Col_Status'), (TX 'Col_Owner')) @($mr) 'tblManualChecks')
        $lastM = 5 + $man.Count
        $dvm = $ws.DataValidations.AddListValidation("D6:D$lastM"); foreach ($s in $st) { $dvm.Formula.Values.Add($s) }
        Add-AdXlRule $ws "A6:E$lastM" "`$D6=`"$($st[2])`"" '#14532D' '#E3F1E8'
        $ws.Cells["A6:C$lastM"].Style.WrapText = $true
        Set-AdXlWidths $ws @(44, 60, 50, 16, 18)
    }

    # ---------- Sammanfattning ----------
    $ws = $wsSum
    $created = Get-Date -Format 'yyyy-MM-dd HH:mm'
    $headTitle = if ($customer) { "$title – $customer" } else { $title }
    $scopeLine = TX 'Cover_Scope'
    Add-AdXlTitle $ws $headTitle "$scopeLine · $((TX 'Basis_Line') -f $exportName) · $((TX 'Created') -f $created)" '' -Columns 12 -Accent $orange
    $areasUsed = @($Data.AreaOrder | Where-Object { $a = $_; @($impr | Where-Object Area -eq $a).Count })
    $kp = @(@{ L = (TX 'Sheet_Proposals'); V = $impr.Count; S = ((TX 'Kpi_Areas') -f $areasUsed.Count); C = $orange })
    foreach ($s in $Data.SevOrder) {
        $nS = @($impr | Where-Object Severity -eq $s).Count
        if ($s -eq 'CRITICAL' -and -not $nS) { continue }
        $sub = switch ($s) { 'CRITICAL' { TX 'Kpi_High' } 'HIGH' { TX 'Kpi_High' } 'MEDIUM' { TX 'Kpi_Medium' } default { TX 'Kpi_Info' } }
        $kp += @{ L = (SevName $s); V = $nS; S = $sub; C = $sevBar[$s]; VC = $(if ($s -in 'CRITICAL', 'HIGH') { '#A4262C' } else { '' }) }
    }
    Add-AdXlKpis $ws 4 1 $kp -Span 2
    # per area x severity with data bars
    Add-AdXlSection $ws 'A9' (TX 'Impr_H')
    $sevCols = @($Data.SevOrder | Where-Object { $_ -ne 'CRITICAL' -or @($impr | Where-Object Severity -eq 'CRITICAL').Count })
    $areaRows = foreach ($area in $areasUsed) {
        $items = @($impr | Where-Object Area -eq $area)
        , (@("$(@($cfg.Areas[$area][$lang], $area) | Where-Object { $_ } | Select-Object -First 1)") + @($sevCols | ForEach-Object { $s = $_; @($items | Where-Object Severity -eq $s).Count }) + @($items.Count))
    }
    $areaRows = @($areaRows | Sort-Object { - $_[-1] })
    $sumIdx = @(2..($sevCols.Count + 2))
    [void](Add-AdXlTable $ws 10 1 (@((TX 'Area')) + @($sevCols | ForEach-Object { SevName $_ }) + @((TX 'Total'))) $areaRows 'tblAreas' @{} $sumIdx)
    $lastA = 10 + [math]::Max(1, $areasUsed.Count)
    for ($i = 0; $i -lt $sevCols.Count; $i++) {
        $colL = [OfficeOpenXml.ExcelCellAddress]::new(1, 2 + $i).Address -replace '\d', ''
        Add-AdXlDataBar $ws "${colL}11:$colL$lastA" $sevBar[$sevCols[$i]]
    }
    # links (right side)
    $rc = $sevCols.Count + 4
    $colR = [OfficeOpenXml.ExcelCellAddress]::new(1, $rc).Address -replace '\d', ''
    $row = 9
    Add-AdXlSection $ws "$colR$row" (TX 'Tabs_H')
    $row++
    Set-AdXlLink -Ws $ws -Address "$colR$row" -Sheet $sheetList -Text ((TX 'Tab_List') -f $impr.Count); $row++
    if (@($objRows).Count) { Set-AdXlLink -Ws $ws -Address "$colR$row" -Sheet $sheetObj -Text (TX 'Tab_Objects'); $row++ }
    if ($man.Count) { Set-AdXlLink -Ws $ws -Address "$colR$row" -Sheet $sheetMan -Text (TX 'Tab_Manual'); $row++ }
    $ws.Cells[($lastA + 3), 1].Value = ((TX 'Excel_Note') -f $exportName)
    Set-AdXlStyle $ws.Cells[($lastA + 3), 1] -Color '#5B6472' -Size 9
    $ws.Column(1).Width = 30
    for ($c = 2; $c -le $sevCols.Count + 2; $c++) { $ws.Column($c).Width = 12 }
    $ws.Column($sevCols.Count + 3).Width = 4
    $ws.Column($rc).Width = 30
    for ($c = $rc + 1; $c -le $rc + 4; $c++) { $ws.Column($c).Width = 12 }

    $pkg.Workbook.View.ActiveTab = 0
    try { $pkg.SaveAs([System.IO.FileInfo]::new($Path)) } finally { $pkg.Dispose() }
    return $Path
}
