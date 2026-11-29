function Build-EntraWordReport {
    <#
        Builds a Word system-documentation report (.docx) from an export, in pure
        PowerShell - it writes the Office Open XML parts and zips them, so it needs
        neither Word installed nor any extra module.

        This first milestone lays down the whole document skeleton (cover page,
        table of contents, and every section heading so the TOC is complete) and
        fills section 1 (Inledning / Versionshantering). The remaining sections are
        placeholders that we fill in area by area.

        Metadata that isn't in Microsoft Graph (author, customer, contacts, logos,
        version) comes from Entra\Config\WordReportProfile.psd1; anything blank is
        shown as a [placeholder] so it's easy to complete in Word.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ExportsRoot,
        [string]$SourceFolder,
        [string]$Language = 'sv',
        [string]$ConsultantLogo,
        [string]$CustomerLogo
    )

    $src = if ($SourceFolder) { $SourceFolder } else { Resolve-AutodocSource -ExportsRoot $ExportsRoot }
    if (-not $src) { Write-Host "No export to build a Word report from." -ForegroundColor Yellow; return }
    $lang = if ("$Language" -eq 'en') { 'en' } else { 'sv' }

    # ---- profile (metadata that isn't in Graph) ----
    $entraRoot = Split-Path (Split-Path (Split-Path $PSScriptRoot))   # Functions\Reports\Word -> Entra
    # document text per language (sv / en) - editable in Config\wordText.json
    $txtAll = @{}
    $txtFile = Join-Path $entraRoot 'Config\wordText.json'
    if (Test-Path $txtFile) { try { $txtAll = Read-AutodocJson -Path $txtFile -AsHashtable } catch { $txtAll = @{} } }
    function T($k) { $e = $txtAll[$k]; if ($e -and "$($e[$lang])") { "$($e[$lang])" } elseif ($e -and "$($e['en'])") { "$($e['en'])" } else { "[$k]" } }
    $prof = @{}
    $profilePath = Join-Path $entraRoot 'Config\WordReportProfile.json'
    if (Test-Path $profilePath) { try { $prof = Read-AutodocJson -Path $profilePath -AsHashtable } catch { $prof = @{} } }
    # real values live centrally in Config\WordReportProfile.json; a blank field falls back to the per-language default/placeholder in Config\wordText.json
    $consultant = if ("$($prof.ConsultantCompany)") { "$($prof.ConsultantCompany)" } else { T 'ConsultantPlaceholder' }
    $author     = if ("$($prof.Author)") { "$($prof.Author)" } else { T 'AuthorPlaceholder' }
    $customer   = if ("$($prof.CustomerName)") { "$($prof.CustomerName)" } else { T 'CustomerPlaceholder' }
    $docId      = if ("$($prof.DocumentId)") { "$($prof.DocumentId)" } else { T 'DocIdDefault' }
    $version    = if ("$($prof.Version)")    { "$($prof.Version)" }    else { '1.0' }
    $firstChg   = if ("$($prof.FirstChange)"){ "$($prof.FirstChange)" }else { T 'FirstChangeDefault' }
    $today      = Get-Date -Format 'yyyy-MM-dd'

    # logos: GUI parameter -> cached logo (files\cache\logos) -> profile -> text placeholder
    $logoImgDir = Join-Path $entraRoot 'files\cache\logos'
    function CachedLogo($base) { if (Test-Path $logoImgDir) { $f = Get-ChildItem -Path $logoImgDir -Filter "$base.*" -ErrorAction SilentlyContinue | Select-Object -First 1; if ($f) { return $f.FullName } } ; return '' }
    $consultantLogo = if ($ConsultantLogo -and (Test-Path $ConsultantLogo)) { $ConsultantLogo } elseif (CachedLogo 'companylogo') { CachedLogo 'companylogo' } elseif ("$($prof.ConsultantLogo)" -and (Test-Path "$($prof.ConsultantLogo)")) { "$($prof.ConsultantLogo)" } else { '' }
    $customerLogo   = if ($CustomerLogo   -and (Test-Path $CustomerLogo))   { $CustomerLogo }   elseif (CachedLogo 'clientlogo')  { CachedLogo 'clientlogo' }  elseif ("$($prof.CustomerLogo)"   -and (Test-Path "$($prof.CustomerLogo)"))   { "$($prof.CustomerLogo)" }   else { '' }

    $tenant = @(Get-AutodocExportData -ExportFolder $src -BaseName 'TenantInformation') | Select-Object -First 1
    # customer name: the profile value if one is set, otherwise the tenant's name from the export
    if (-not "$($prof.CustomerName)" -and $tenant -and "$($tenant.TenantName)".Trim()) { $customer = "$($tenant.TenantName)".Trim() }
    $users   = @(Get-AutodocExportData -ExportFolder $src -BaseName 'UserInformation')
    $groups  = @(Get-AutodocExportData -ExportFolder $src -BaseName 'EntraGroups')
    $apps    = @(Get-AutodocExportData -ExportFolder $src -BaseName 'AppRegEnterpriseApps')
    $domains = @(Get-AutodocExportData -ExportFolder $src -BaseName 'TenantInformationDomain')
    $licenses = @(Get-AutodocExportData -ExportFolder $src -BaseName 'LicensesInformation')
    $eapps    = @(Get-AutodocExportData -ExportFolder $src -BaseName 'EnterpriseApps')
    $rbac     = @(Get-AutodocExportData -ExportFolder $src -BaseName 'RBAC')
    $sspr     = @(Get-AutodocExportData -ExportFolder $src -BaseName 'PasswordReset') | Select-Object -First 1
    $caRoot   = @(Get-AutodocExportData -ExportFolder $src -BaseName 'ConditionalAccess') | Select-Object -First 1
    $caPol    = @($caRoot.ConditionalAccessPolicies)
    $namedLoc = @($caRoot.ConditionalAccessNamedLocations)
    $vals     = Get-WordTemplateValues -SourceFolder $src
    # counts computed directly from the raw data (independent of the resolver)
    $uGuests   = @($users | Where-Object { "$($_.UserType)" -eq 'Guest' }).Count
    $uMembers  = @($users | Where-Object { "$($_.UserType)" -ne 'Guest' }).Count
    $uEnabled  = @($users | Where-Object { $_.AccountEnabled }).Count
    $uDisabled = @($users | Where-Object { -not $_.AccountEnabled }).Count
    $rbacActive   = @($rbac | Where-Object { $_.RecordType -eq 'RoleAssignmentActive' }).Count     # same rule as the Excel RBAC sheet
    $rbacEligible = @($rbac | Where-Object { $_.RecordType -eq 'RoleAssignmentEligible' }).Count
    $caEnabled  = @($caPol | Where-Object { "$($_.State)" -eq 'enabled' }).Count
    $caReport   = @($caPol | Where-Object { "$($_.State)" -match 'report' }).Count
    $caDisabled = @($caPol | Where-Object { "$($_.State)" -eq 'disabled' }).Count
    $appMulti   = @($apps | Where-Object { "$($_.SignInAudience)" -match 'MultipleOrgs|PersonalMicrosoftAccount' }).Count
    $appSingle  = (@($apps).Count - $appMulti)
    $ssoYes = @($eapps | Where-Object { $_.SSOConfigured -eq $true -or "$($_.SSOConfigured)" -eq 'True' }).Count
    $ssoNo  = (@($eapps).Count - $ssoYes)
    # ---- tenant-structure figures (all from the exported JSON) ----
    function Num($n) { ([int]$n).ToString('N0', [Globalization.CultureInfo]::InvariantCulture) -replace ',', ' ' }
    function Pct($v) { $s = '{0:0.#}' -f [double]$v; if ($lang -eq 'sv') { $s = $s -replace '\.', ',' }; "$s %" }
    $rbacAssign = @($rbac | Where-Object { "$($_.RecordType)" -like 'RoleAssignment*' })
    if (-not $rbacAssign.Count) { $rbacAssign = @($rbac | Where-Object { "$($_.RoleDefinitionName)" }) }

    # ---- OOXML building blocks ----
    function XmlEsc([string]$s) { if ($null -eq $s) { return '' }; $s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' }
    function Par {
        param([string]$Text = '', [string]$Style = '', [string]$Align = '', [switch]$Bold, [int]$Size = 0, [string]$Color = '')
        $ppr = ''; if ($Style) { $ppr += "<w:pStyle w:val='$Style'/>" }; if ($Align) { $ppr += "<w:jc w:val='$Align'/>" }
        $rpr = ''; if ($Bold) { $rpr += '<w:b/>' }; if ($Size) { $rpr += "<w:sz w:val='$Size'/><w:szCs w:val='$Size'/>" }; if ($Color) { $rpr += "<w:color w:val='$Color'/>" }
        $ppr = if ($ppr) { "<w:pPr>$ppr</w:pPr>" } else { '' }; $rpr = if ($rpr) { "<w:rPr>$rpr</w:rPr>" } else { '' }
        "<w:p>$ppr<w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc $Text)</w:t></w:r></w:p>"
    }
    # bold red heading + red line, used where the export SHOULD have data but none was found
    function RedMissing($heading) {
        (Par -Text "$($heading):" -Bold -Color 'C00000') + (Par -Text (T 'NoData') -Color 'C00000')
    }
    # neutral grey note (text comes from the language file)
    function GreyPar($k) { Par -Text (T $k) -Color '808080' }
    function Manual { GreyPar 'Manual' }
    function H1($t) { Par -Text $t -Style 'Heading1' }
    # grey working notes for the consultant, in the document's language
    $noteSv = @{
        'Add data from EntraID Authentication methods | Policies' = 'Lägg till uppgifter från Entra ID: Autentiseringsmetoder | Principer'
        'Add data from the KPI workbook sheet 05 Groups, see also the SVG maps Groups and Group owners' = 'Lägg till uppgifter från KPI-arbetsboken, fliken 05 Grupper; se även kartorna Grupper och Gruppägare'
        'Add data from the KPI workbook sheet 06 Conditional Access, see also the SVG map Conditional Access' = 'Lägg till uppgifter från KPI-arbetsboken, fliken 06 Villkorlig åtkomst; se även kartan Villkorlig åtkomst'
        'Add data from the KPI workbook sheet 07 App registrations, see also the SVG map App registrations' = 'Lägg till uppgifter från KPI-arbetsboken, fliken 07 Appregistreringar; se även kartan Appregistreringar'
        'Add data from the KPI workbook sheet 08 Enterprise apps, see also the SVG map Enterprise apps' = 'Lägg till uppgifter från KPI-arbetsboken, fliken 08 Företagsappar; se även kartan Företagsappar'
        'Add data from the KPI workbook sheet 09 RBAC, see also the SVG maps Directory roles and Privileged access' = 'Lägg till uppgifter från KPI-arbetsboken, fliken 09 RBAC; se även kartorna Katalogroller och Privilegierad åtkomst'
        'Add the SVG map Users (types, domains, auth, titles), panel Authentication methods' = 'Lägg till kartan Användare, rutan Autentiseringsmetoder'
        'See the SVG map Password reset (SSPR)' = 'Se kartan Lösenordsåterställning (SSPR)'
    }
    function Note($t) { if ($lang -eq 'sv' -and $noteSv.ContainsKey($t)) { $t = $noteSv[$t] }; Par -Text $t -Color '808080' }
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
        param([object[]]$Rows, [int[]]$ColW, [switch]$Header, [switch]$BoldFirstCol, [int]$FontSize = 0, [switch]$BoldLastRow, [switch]$NoTranslate)
        $total = ($ColW | Measure-Object -Sum).Sum
        $grid = ($ColW | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
        $trs = ''
        # label columns: the first one, and the third in a two-pair table (Category | Value | Category | Value)
        $labelCol = @{ 0 = $true }
        if ($Rows.Count -and @($Rows[0]).Count -eq 4 -and "$($Rows[0][0])" -eq "$($Rows[0][2])") { $labelCol[2] = $true }
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            $tcs = ''
            for ($c = 0; $c -lt $Rows[$r].Count; $c++) {
                $hdr = ($Header -and $r -eq 0)
                $dataIdx = if ($Header) { $r - 1 } else { $r }
                $shd = if ($hdr) { "<w:shd w:val='clear' w:color='auto' w:fill='0B2545'/>" } elseif ($dataIdx % 2 -eq 1) { "<w:shd w:val='clear' w:color='auto' w:fill='F4F6F9'/>" } else { '' }
                $b = ($hdr -or ($BoldFirstCol -and $c -eq 0) -or ($BoldLastRow -and $r -eq $Rows.Count - 1))
                $col = if ($hdr) { "<w:color w:val='FFFFFF'/>" } else { '' }
                $sz = if ($FontSize -gt 0) { "<w:sz w:val='$FontSize'/><w:szCs w:val='$FontSize'/>" } else { '' }
                $rpr = if ($b -or $col -or $sz) { "<w:rPr>$(if($b){'<w:b/>'})$col$sz</w:rPr>" } else { '' }
                # headings and first-column labels are translated like the other documents; other cells only as values (Yes/No, Enabled ...)
                $cellText = "$($Rows[$r][$c])"
                if ($cellText -and -not $NoTranslate) { $cellText = if ($hdr -or $labelCol.ContainsKey($c)) { ConvertTo-AdLang $cellText } else { ConvertTo-AdLang $cellText -ValuesOnly } }
                $tcs += "<w:tc><w:tcPr><w:tcW w:w='$($ColW[$c])' w:type='dxa'/>$shd</w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc $cellText)</w:t></w:r></w:p></w:tc>"
            }
            $trs += "<w:tr>$tcs</w:tr>"
        }
        "<w:tbl><w:tblPr><w:tblW w:w='$total' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='0B2545'/><w:left w:val='nil'/><w:bottom w:val='single' w:sz='4' w:color='E1E6EC'/><w:right w:val='nil'/><w:insideH w:val='single' w:sz='4' w:color='E1E6EC'/><w:insideV w:val='nil'/></w:tblBorders><w:tblCellMar><w:top w:w='40' w:type='dxa'/><w:left w:w='100' w:type='dxa'/><w:bottom w:w='40' w:type='dxa'/><w:right w:w='100' w:type='dxa'/></w:tblCellMar></w:tblPr><w:tblGrid>$grid</w:tblGrid>$trs</w:tbl>"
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

    # A map as a vector picture: Word shows the SVG itself (Word 2016 and later), with a plain
    # PNG as the fallback picture that the file format requires. No web browser is needed.
    function MapDrawing($svgPath, $maxWidthInch) {
        if (-not $svgPath -or -not (Test-Path -LiteralPath $svgPath)) { return $null }
        try { $text = ConvertTo-AdWordSvg -Svg (Get-Content -Raw -LiteralPath $svgPath -Encoding UTF8) }
        catch { Write-Host "  Map not added to Word ($(Split-Path $svgPath -Leaf)): $($_.Exception.Message)" -ForegroundColor DarkYellow; return $null }
        $pw = 1400.0; $ph = 800.0
        if ($text -match "<svg[^>]*\swidth=['""]([\d.]+)") { $pw = [double]::Parse($Matches[1], [cultureinfo]::InvariantCulture) }
        if ($text -match "<svg[^>]*\sheight=['""]([\d.]+)") { $ph = [double]::Parse($Matches[1], [cultureinfo]::InvariantCulture) }
        $script:imgSeq++
        $id = $script:imgSeq
        $tmpBase = Join-Path ([System.IO.Path]::GetTempPath()) ("wrmap_" + [guid]::NewGuid().ToString('N'))
        [System.IO.File]::WriteAllText("$tmpBase.svg", $text, (New-Object System.Text.UTF8Encoding($false)))
        New-AdPlainPng -Path "$tmpBase.png" -Width 400 -Height ([int][math]::Max(1, 400 * $ph / $pw))
        $images.Add(@{ Path = "$tmpBase.png"; MediaName = "image$id.png"; RelId = "rIdImg$id" })
        $images.Add(@{ Path = "$tmpBase.svg"; MediaName = "image$id.svg"; RelId = "rIdSvg$id" })
        $wEmu = [int]($maxWidthInch * 914400); $hEmu = [int]($maxWidthInch * 914400 * $ph / $pw)
        "<w:drawing><wp:inline distT='0' distB='0' distL='0' distR='0' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'><wp:extent cx='$wEmu' cy='$hEmu'/><wp:docPr id='$id' name='Map$id'/><a:graphic xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:pic xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:nvPicPr><pic:cNvPr id='$id' name='Map$id'/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed='rIdImg$id'><a:extLst><a:ext uri='{96DAC541-7B7A-43D3-8B79-37D633B846F1}'><asvg:svgBlip xmlns:asvg='http://schemas.microsoft.com/office/drawing/2016/SVG/main' r:embed='rIdSvg$id'/></a:ext></a:extLst></a:blip><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x='0' y='0'/><a:ext cx='$wEmu' cy='$hEmu'/></a:xfrm><a:prstGeom prst='rect'><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"
    }

    function Get-MapPng($namePattern, $builder, $maxWidthInch) {
        $svgDir = Join-Path $src 'Report\svg'
        $find = { Get-ChildItem -Path $svgDir -Filter "*$namePattern*.svg" -ErrorAction SilentlyContinue | Sort-Object LastWriteTime | Select-Object -Last 1 }
        # rebuild the map first so it is in the document's language and shows the current data
        if ($builder) { try { & $builder | Out-Null } catch { } }
        $svg = & $find
        if (-not $svg) { return $null }
        return (MapDrawing $svg.FullName $maxWidthInch)
    }

    # ---- simple horizontal bar chart (SVG -> PNG) for KPI distributions ----
    # ---- KPI subsection: H2 + 2-col table (+ optional bar) from label/value pairs ----
    # ---- tables copied from the Excel KPI workbook: Word shows exactly the same data as Excel ----
    $kpiMaxRows = 20
    $kpiSheets = [ordered]@{}
    $kpiRead = $false
    try {
        Import-Module ImportExcel -ErrorAction Stop
        $dashName = if ($lang -eq 'sv') { 'Instrumentpanel' } else { 'Dashboard' }      # the workbook must be in the document's language
        $kpiFile = $null
        foreach ($kf in @(Get-ChildItem -Path (Join-Path $src 'Report\excelkpi') -Filter '*.xlsx' -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending)) {
            $ok = $false
            try { $kp = Open-ExcelPackage -Path $kf.FullName; $ok = @($kp.Workbook.Worksheets | ForEach-Object Name) -contains $dashName; Close-ExcelPackage $kp -NoSave } catch { $ok = $false }
            if ($ok) { $kpiFile = $kf.FullName; break }
        }
        if (-not $kpiFile) {
            Write-Host "  Building the KPI workbook so the Word file can show the same tables..." -ForegroundColor DarkGray
            $kpiFile = @(Build-EntraExcelReport -ExportsRoot $ExportsRoot -SourceFolder $src) | Where-Object { "$_" -like '*.xlsx' } | Select-Object -Last 1
        }
        if ($kpiFile -and (Test-Path -LiteralPath $kpiFile)) { $kpiSheets = Read-AdKpiTables -Path $kpiFile; $kpiRead = $true }
    }
    catch { Write-Host "  The KPI workbook could not be read for the Word file: $($_.Exception.Message)" -ForegroundColor DarkYellow }

    function KpiTables([string]$num, [string[]]$Only) {
        if (-not $kpiRead) { return (GreyPar 'KPI_missing') }
        $sh = $kpiSheets[$num]
        if (-not $sh) { return '' }
        $x = [System.Text.StringBuilder]::new()
        $sheetTitle = $sh.Sheet -replace '^\d+\s+', ''
        $first = $true
        foreach ($t in $sh.Tables) {
            if ($Only -and $Only -notcontains $t.Name) { continue }
            if ($first) { [void]$x.Append(((Par -Text ((T 'KPI_from_sheet') -f $sh.Sheet) -Color '808080') -replace '^<w:p><w:pPr>', '<w:p><w:pPr><w:keepNext/>' -replace '^<w:p><w:r>', '<w:p><w:pPr><w:keepNext/></w:pPr><w:r>')); $first = $false }
            $rows = @($t.Rows)
            if (-not $rows.Count) { continue }
            $hdrRow = $rows[0]
            $body = @($rows | Select-Object -Skip 1)
            $total = $null
            if ($t.HasTotal -and $body.Count) { $total = $body[$body.Count - 1]; $body = @($body | Select-Object -First ($body.Count - 1)) }
            $n = $body.Count
            $all = @(, $hdrRow) + @($body | Select-Object -First $kpiMaxRows)
            $withTotal = [bool]($total -and $n -le $kpiMaxRows)
            if ($withTotal) { $all += , $total }
            # caption kept on the same page as its table
            [void]$x.Append(((Par -Text $(if ($t.Caption) { $t.Caption } else { $sheetTitle }) -Bold) -replace '^<w:p><w:r>', '<w:p><w:pPr><w:keepNext/></w:pPr><w:r>'))
            # column widths from the content: the longest word of the heading and the longest cell (capped)
            $nc = @($hdrRow).Count
            $weights = for ($ci = 0; $ci -lt $nc; $ci++) {
                $longWord = (@("$($hdrRow[$ci])" -split '\s+') | ForEach-Object { $_.Length } | Measure-Object -Maximum).Maximum
                $longCell = (@($all | ForEach-Object { "$($_[$ci])".Length }) | Measure-Object -Maximum).Maximum
                [math]::Max(4, [math]::Max($longWord + 1, [math]::Min(28, $longCell)))
            }
            $sum = ($weights | Measure-Object -Sum).Sum; if ($sum -le 0) { $sum = 1 }
            $colW = @($weights | ForEach-Object { [int](9000 * $_ / $sum) })
            $fs = if (@($hdrRow).Count -gt 7) { 14 } elseif (@($hdrRow).Count -gt 5) { 17 } else { 0 }
            [void]$x.Append((Tbl -Header -Rows $all -ColW $colW -FontSize $fs -BoldLastRow:$withTotal -NoTranslate))
            if ($n -gt $kpiMaxRows) { [void]$x.Append((Par -Text ((T 'KPI_rows_cut') -f $kpiMaxRows, $n, $sh.Sheet) -Color '808080')) }
            [void]$x.Append((Par ''))
        }
        $x.ToString()
    }

    # ---- body ----
    $sb = [System.Text.StringBuilder]::new()

    # KPI cards: the same figures as the cards at the top of each Excel KPI sheet
    $kpiCards = try { Get-KpiCardData -SourceFolder $src } catch { [ordered]@{} }
    function CardVal($area, $label) {
        $c = @($kpiCards[$area] | Where-Object { $_.Label -eq $label }) | Select-Object -First 1
        if ($c -and "$($c.Value)" -match '^\d+$') { Num $c.Value } elseif ($c) { "$($c.Value)" } else { '' }
    }
    function KpiCards($area) {
        $cards = @($kpiCards[$area])
        if (-not $cards.Count) { return '' }
        $per = if ($cards.Count -le 6) { $cards.Count } else { [math]::Ceiling($cards.Count / 2) }
        $xml = ''
        for ($i = 0; $i -lt $cards.Count; $i += $per) {
            $chunk = @($cards[$i..([math]::Min($i + $per, $cards.Count) - 1)])
            $w = [int](9000 / $chunk.Count)
            $xml += Tbl -Header -Rows @(@($chunk | ForEach-Object { $_.Label }), @($chunk | ForEach-Object { CardVal $area $_.Label })) -ColW @(1..$chunk.Count | ForEach-Object { $w })
            $xml += Par ''
        }
        $xml
    }

    # ---- shared figures (same as the dashboard map and the Excel dashboard) ----
    $af = Get-AdFacts -SourceFolder $src
    $tName = if ("$($af.Tenant.Name)") { $af.Tenant.Name } else { $customer }
    function NumOr($v) { if ($null -eq $v) { '–' } else { Num $v } }

    # cover
    $cLogo = LogoDrawing $consultantLogo 1.6
    $kLogo = LogoDrawing $customerLogo 2.6
    $brief = @()
    if ($af.Users) { $brief += @{ V = (Num $af.Users.Total); L = (T 'Brief_Users') } }
    if ($af.Groups) { $brief += @{ V = (Num $af.Groups.Total); L = (T 'Brief_Groups') } }
    if ($af.Apps) { $brief += @{ V = (Num $af.Apps.Total); L = (T 'Brief_Apps') } }
    if ($af.CA) { $brief += @{ V = (Num $af.CA.Total); L = (T 'Brief_CA') } }
    $meta = @(
        , @((T 'Cover_Customer'), $customer)
        , @((T 'Cover_Tenant'), "$($af.Tenant.Domain)")
        , @((T 'Cover_Export'), "$($af.Tenant.ExportDate)")
        , @((T 'Cover_Version'), "$version · $today")
        , @((T 'Cover_By'), $author)
        , @((T 'Cover_Class'), $(if ("$($prof.Classification)") { "$($prof.Classification)" } else { T 'Cover_ClassDefault' }))
    )
    [void]$sb.Append((New-AdWordCover -Eyebrow (T 'Cover_Eyebrow') -Accent '0F6CBD' -Title $tName -Sub1 'Microsoft Entra ID' -Sub2 (T 'Cover_Sub') `
        -Meta $meta -BriefTitle (T 'Cover_Brief') -Brief $brief -ConsultantDrawing $cLogo -ConsultantText "[$("$consultant".Trim('[', ']')) logo]" `
        -CustomerDrawing $kLogo -CustomerText (T 'Cover_CustomerLogo') -DocTitle "$(T 'Cover_Eyebrow') Microsoft Entra ID" -Date $today -InfoTitle (T 'Cover_Info')))

    # table of contents (populated when the field is updated in Word)
    [void]$sb.Append((Par -Text (T 'TOC_Title') -Style 'TOCHeading'))
    [void]$sb.Append("<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> TOC \o &quot;1-3&quot; \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t xml:space='preserve'>$(XmlEsc (T 'TOC_Placeholder'))</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>")
    [void]$sb.Append((PageBreak))

    # ============ Sammanfattning (facts only) ============
    [void]$sb.Append((H1 (T 'Sum_H')))
    if ($af.Users) {
        $envTxt = if ($af.Groups -and $af.Groups.OnPrem -gt 0 -or "$($af.Tenant.Env)" -match 'Onprem|on-prem|Hybrid') { (T 'Sum_EnvHybrid') -f (Pct (100 * $(if ($af.Groups -and $af.Groups.Total) { $af.Groups.OnPrem / $af.Groups.Total } else { 0 }))) } else { T 'Sum_EnvCloud' }
        [void]$sb.Append((Par ((T 'Sum_p1') -f $tName, (Num $af.Users.Total), (Num $af.Users.Guests), $envTxt, $af.Tenant.ExportDate)))
    }
    $tiles = @()
    if ($af.Users) { $tiles += @{ L = (T 'Sum_K_Users'); V = (Num $af.Users.Total); S = ((T 'Sum_K_UsersSub') -f (Pct (100 * $af.Users.Enabled / [math]::Max(1, $af.Users.Total)))) } }
    if ($af.Users -and $af.Users.HasRegistration -and $af.Users.Members) { $mp = 100 * $af.Users.Mfa / $af.Users.Members; $tiles += @{ L = (T 'Sum_K_Mfa'); V = (Pct ([math]::Round($mp))); S = ((T 'Sum_K_Of') -f (Num $af.Users.Mfa), (Num $af.Users.Members)) } }
    if ($af.Licences -and $af.Licences.Units) { $lp = 100 * $af.Licences.Used / $af.Licences.Units; $tiles += @{ L = (T 'Sum_K_Lic'); V = (Pct ([math]::Round($lp))); S = ((T 'Sum_K_Of') -f (Num $af.Licences.Used), (Num $af.Licences.Units)) } }
    if ($tiles.Count) { [void]$sb.Append((New-AdWordTiles -Tiles $tiles)); [void]$sb.Append((Par '')) }
    $facts = @()
    $facts += , @((T 'Sum_F_Devices'), (NumOr $af.Tenant.Devices))
    if ($af.Groups) { $facts += , @((T 'Sum_F_Groups'), (Num $af.Groups.Total)) }
    if ($af.Domains) { $facts += , @((T 'Sum_F_Domains'), (Num $af.Domains.Total)) }
    if ($af.CA) { $facts += , @((T 'Sum_F_CA'), ((T 'Sum_K_Of') -f $af.CA.Enabled, $af.CA.Total)) }
    if ($af.Apps) { $facts += , @((T 'Sum_F_Apps'), (Num $af.Apps.Total)) }
    if ($af.EntApps) { $facts += , @((T 'Sum_F_Sso'), ((T 'Sum_K_Of') -f (Num $af.EntApps.Sso), (Num $af.EntApps.Total))) }
    if ($af.Rbac) { $facts += , @((T 'Sum_F_Roles'), (Num $af.Rbac.Total)) }
    if ($af.Licences) { $facts += , @((T 'Sum_F_Lic'), (Num $af.Licences.Products.Count)) }
    [void]$sb.Append((H2 (T 'Sum_Facts_H')))
    [void]$sb.Append((New-AdWordFactTable -Pairs $facts))
    [void]$sb.Append((Par ''))
    [void]$sb.Append((PageBreak))

    # ============ 1 Inledning ============
    $boldWords = @('Kundens', 'Kunden', 'Kund', 'Leverantören', 'Leverantör', 'Konsultbolaget', 'Konsultbolag', "$customer", "$consultant")
    [void]$sb.Append((H1 (T 'S1')))
    [void]$sb.Append((Par (T 'CH1_p1')))
    [void]$sb.Append((Par (T 'CH1_p2')))
    [void]$sb.Append((Par (T 'CH1_p3')))
    [void]$sb.Append((Par (T 'CH1_p4')))
    [void]$sb.Append((Par (T 'CH1_p5')))
    [void]$sb.Append((H2 (T 'CH1_1')))
    [void]$sb.Append((ParBold ((T 'CH1_1_body') -f $customer) $boldWords))
    [void]$sb.Append((BulletBold (T 'CH1_1_b1') $boldWords))
    [void]$sb.Append((BulletBold (T 'CH1_1_b2') $boldWords))
    [void]$sb.Append((BulletBold ((T 'CH1_1_b3') -f $consultant) $boldWords))
    [void]$sb.Append((H2 (T 'S1_1')))
    [void]$sb.Append((Par (T 'S1_1_body')))
    [void]$sb.Append((H2 (T 'CH1_3')))
    [void]$sb.Append((Tbl -Header -Rows @(@((T 'L_Document'), (T 'L_Reference')), @((T 'Ref_docLabel'), 'N/A')) -ColW @(5000, 4000)))
    [void]$sb.Append((H2 (T 'S1_2')))
    [void]$sb.Append((Tbl -Header -Rows @(@((T 'F_Version'), (T 'F_Date'), (T 'L_ChangedBy'), (T 'L_Change')), @($version, $today, $author, $firstChg)) -ColW @(1200, 1800, 3000, 3000)))

    # ============ 2 Förvaltning och support ============
    [void]$sb.Append((H1 (T 'S2')))
    [void]$sb.Append((H2 (T 'CH2_1')))
    [void]$sb.Append((Par (T 'CH2_1_body')))
    [void]$sb.Append((H2 (T 'CH2_2')))
    [void]$sb.Append((Tbl -Header -Rows @(
                @('Role', 'Name', 'Phone', 'Email'),
                @('Operations', 'Operationsdesk', 'XXX-XXX-XXX', 'autodoc.@contoso.se'),
                @('Support', 'Supportdesk', 'XXX-XXX-XXX', 'autodoc.@contoso.se')
            ) -ColW @(2000, 2500, 2200, 2800)))
    [void]$sb.Append((H2 (T 'S2_customer')))
    [void]$sb.Append((Tbl -Header -Rows @(
                @('Role', 'Name', 'Phone', 'Email'),
                @('', '', '', '')
            ) -ColW @(2000, 2500, 2200, 2800)))

    # ============ 3 Allmän systembeskrivning ============
    [void]$sb.Append((H1 (T 'CH3_general')))
    [void]$sb.Append((Par (T 'CH3_gen_p1')))
    [void]$sb.Append((Par (T 'CH3_gen_p2')))

    # ============ 4 Arkitektur och konfiguration ============
    [void]$sb.Append((H1 (T 'S3')))
    [void]$sb.Append((Par (T 'S3_intro')))

    [void]$sb.Append((H2 (T 'S3_1')))
    if ($tenant) {
        # Table 1 - tenant identity
        $trows = @(
            @('Category', 'Value'),
            @('Tenant', "$($tenant.TenantName)"),
            @('Tenant ID', "$($tenant.TenantId)"),
            @('Primary domain', "$($tenant.PrimaryDomain)"),
            @('Country', "$($tenant.CountryCode)")
        )
        [void]$sb.Append((Tbl -Header -BoldFirstCol -Rows $trows -ColW @(3000, 6000)))
        [void]$sb.Append((Par ''))
        # narrative summary (figures filled from the JSON)
        [void]$sb.Append((Par ((T 'CH4_text_p1') -f (CardVal 'Dashboard' 'Users'), (CardVal 'Dashboard' 'Devices'), (CardVal 'Dashboard' 'Assigned licences'), (CardVal 'Dashboard' 'Purchased SKUs'), (CardVal 'Dashboard' 'Unused units'))))
        [void]$sb.Append((Par ((T 'CH4_text_p2') -f (CardVal 'Dashboard' 'Total groups'), (CardVal 'Dashboard' 'Security groups'), (CardVal 'Dashboard' 'Microsoft 365 groups'), (CardVal 'Dashboard' 'Total app registrations'), (CardVal 'Dashboard' 'Apps with service principal'), (CardVal 'Dashboard' 'Distinct roles'), (CardVal 'Dashboard' 'Role assignments'), (CardVal 'Dashboard' 'Privileged assignments'))))
        [void]$sb.Append((Par ''))
        # Table 2 - key figures (two label/value pairs per row)
        $krows = @(, @('Category', 'Value', 'Category', 'Value'))
        foreach ($pair in @(@('Users', 'Total groups'), @('Devices', 'Security groups'), @('Assigned licences', 'Microsoft 365 groups'),
                @('Purchased SKUs', 'Total app registrations'), @('Unused units', 'Apps with service principal'),
                @('Distinct roles', 'Role assignments'), @('Privileged assignments', ''))) {
            $krows += , @($pair[0], (CardVal 'Dashboard' $pair[0]), $pair[1], $(if ($pair[1]) { CardVal 'Dashboard' $pair[1] } else { '' }))
        }
        [void]$sb.Append((Tbl -Header -Rows $krows -ColW @(2600, 1900, 2600, 1900)))
    }
    else { [void]$sb.Append((RedMissing (T 'S3_1'))) }

    [void]$sb.Append((H2 (T 'S3_2')))
    if ($tenant -and "$($tenant.HybridStatus)") {
        $envLabel = "$($tenant.HybridStatus)"
        $syncU = @($users | Where-Object { $_.OnPremisesSyncEnabled }).Count
        $syncG = @($groups | Where-Object { $_.OnPremisesSyncEnabled }).Count
        if ($envLabel -match 'Onprem') {
            [void]$sb.Append((ParBold ((T 'S3_2_hybrid') -f $envLabel, $syncU, $syncG) @('Vilket synkverktyg (Entra Connect eller Cloud Sync) som används framgår inte av katalogdatan.', 'Which sync tool (Entra Connect or Cloud Sync) is used is not exposed by the directory data.')))
        }
        else { [void]$sb.Append((Par ((T 'S3_2_cloud') -f $envLabel))) }
    }
    else { [void]$sb.Append((RedMissing (T 'S3_2'))) }

    [void]$sb.Append((H2 (T 'S3_3')))
    if ($domains.Count) {
        $domUsers = @{}
        $umdDom = try { Get-UsersMapData -SourceFolder $src } catch { $null }
        if ($umdDom) { foreach ($x in @($umdDom.Domains)) { $domUsers["$($x.Name)".ToLower()] = [int]$x.Count } }
        $drows = @(, @('Domain', 'Type', 'Default', 'Users'))
        foreach ($d in ($domains | Sort-Object @{ E = { - [int][bool]$_.IsDefault } }, Domain)) {
            $du = $domUsers["$($d.Domain)".ToLower()]
            $drows += , @("$($d.Domain)", "$($d.Type)", $(if ($d.IsDefault) { T 'L_Yes' } else { '' }), $(if ($du) { Num $du } else { '0' }))
        }
        [void]$sb.Append((Tbl -Header -Rows $drows -ColW @(4000, 1900, 1500, 1600)))
    }
    else { [void]$sb.Append((RedMissing (T 'S3_3'))) }

    # ============ 4 Systemkarta ============
    [void]$sb.Append((H1 (T 'S4')))
    [void]$sb.Append((Par (T 'S4_intro')))
    $hubDraw = Get-MapPng 'Hub' { Build-OverviewMapSvg -SourceFolder $src -Style hub } 6.3
    if ($hubDraw) { [void]$sb.Append("<w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r>$hubDraw</w:r></w:p>") }
    else { [void]$sb.Append((RedMissing (T 'S4'))) }

    # ============ 5 Microsoft Entra ID (KPI dashboard + pointer to the Excel workbook) ============
    [void]$sb.Append((H1 (T 'S_KPI')))
    $kpiSvg = Build-KpiDashboardSvg -SourceFolder $src   # always rebuild so the image reflects current data
    if ($kpiSvg -and (Test-Path $kpiSvg)) {
        $kpiDraw = MapDrawing $kpiSvg 6.3
        if ($kpiDraw) { [void]$sb.Append("<w:p><w:pPr><w:jc w:val='center'/></w:pPr><w:r>$kpiDraw</w:r></w:p>"); [void]$sb.Append((Par '')) }
    }
    [void]$sb.Append((Par (T 'KPI_seeExcel')))

    # ============ 6 Systemkonfiguration och inställningar ============
    [void]$sb.Append((H1 (T 'CH6')))

    [void]$sb.Append((H2 (T 'S5_1')))
    [void]$sb.Append((Par (T 'Exp_Users')))
    if ($users.Count) {
        $urows = @(, @((T 'L_Category'), (T 'L_Count')))
        $urows += , @((T 'L_Members'), ('{0:N0}' -f $uMembers))
        $urows += , @((T 'L_GuestsB2B'), ('{0:N0}' -f $uGuests))
        $urows += , @((T 'L_Enabled'), ('{0:N0}' -f $uEnabled))
        $urows += , @((T 'L_Disabled'), ('{0:N0}' -f $uDisabled))
        [void]$sb.Append((Tbl -Header -Rows $urows -ColW @(5000, 4000)))
        $umd = try { Get-UsersMapData -SourceFolder $src } catch { $null }
        if ($umd -and @($umd.Domains).Count) {
            [void]$sb.Append((Par -Text 'Users per domain' -Bold))
            $ddrows = @(, @('Domain', 'Users'))
            foreach ($d in $umd.Domains) { $ddrows += , @("$($d.Name)", (Num $d.Count)) }
            [void]$sb.Append((Tbl -Header -Rows $ddrows -ColW @(6000, 3000)))
        }
        if ($umd -and @($umd.Auth).Count) {
            [void]$sb.Append((Par -Text 'Authentication methods' -Bold))
            $amrows = @(, @('Method', 'Users'))
            foreach ($a in $umd.Auth) { $amrows += , @("$($a.Name)", (Num $a.Count)) }
            [void]$sb.Append((Tbl -Header -Rows $amrows -ColW @(6000, 3000)))
        }
    }
    else { [void]$sb.Append((RedMissing (T 'S5_1'))) }

    [void]$sb.Append((H2 (T 'S5_2')))
    [void]$sb.Append((Par (T 'Exp_Groups')))
    if ($kpiCards['Groups']) { [void]$sb.Append((KpiCards 'Groups')) }
    else { [void]$sb.Append((RedMissing (T 'S5_2'))) }
    [void]$sb.Append((Par (T 'Grp_types_p')))
    [void]$sb.Append((KpiTables '05'))

    [void]$sb.Append((H2 (T 'S5_3')))
    [void]$sb.Append((Par (T 'Exp_RBAC')))
    [void]$sb.Append((KpiCards 'Rbac'))
    if ($rbac.Count) { [void]$sb.Append((Par ((T 'S5_3_body') -f $rbacActive, $rbacEligible))) }
    else { [void]$sb.Append((RedMissing (T 'S5_3'))) }
    [void]$sb.Append((Par (T 'Role_p1')))
    [void]$sb.Append((KpiTables '09'))
    [void]$sb.Append((H2 (T 'S5_4')))
    [void]$sb.Append((Par (T 'Exp_PIM')))
    if ($rbacEligible -gt 0) { [void]$sb.Append((Par ((T 'S5_4_inuse') -f $rbacEligible))) }
    else { [void]$sb.Append((GreyPar 'S5_4_none')) }

    [void]$sb.Append((H2 (T 'S5_5')))
    [void]$sb.Append((Par (T 'Exp_Guests')))
    $guestList = @($users | Where-Object { "$($_.UserType)" -eq 'Guest' })
    if ($guestList.Count) { [void]$sb.Append((Par ((T 'S5_5_some') -f $guestList.Count))) }
    else { [void]$sb.Append((Par (T 'S5_5_none'))) }

    [void]$sb.Append((H2 (T 'S6_1')))
    [void]$sb.Append((Par (T 'Exp_CA')))
    [void]$sb.Append((KpiCards 'ConditionalAccess'))
    if ($caPol.Count) {
        [void]$sb.Append((Par ((T 'S6_1_body') -f $caPol.Count, $caEnabled, $caReport, $caDisabled)))
        [void]$sb.Append((KpiTables '06'))
    }
    else { [void]$sb.Append((RedMissing (T 'S6_1'))) }
    [void]$sb.Append((H2 (T 'S6_3')))
    [void]$sb.Append((Par (T 'Exp_MFA')))
    [void]$sb.Append((GreyPar 'S6_3_body'))
    [void]$sb.Append((Note 'Add the SVG map Users (types, domains, auth, titles), panel Authentication methods'))
    [void]$sb.Append((Note 'Add data from EntraID Authentication methods | Policies'))
    [void]$sb.Append((Tbl -Header -Rows @(@('Name', 'Target', 'Enabled', 'Method'), @('', '', '', ''), @('', '', '', ''), @('', '', '', '')) -ColW @(2600, 2200, 2200, 2000)))

    [void]$sb.Append((H2 (T 'S6_4')))
    [void]$sb.Append((Par (T 'Exp_SSPR')))
    if ($sspr) {
        $enabledState = "$($sspr.EnabledState)$($sspr.Enablement)$($sspr.State)"
        if ($enabledState) { [void]$sb.Append((Par ((T 'S6_4_status') -f $enabledState))) }
        else { [void]$sb.Append((GreyPar 'S6_4_present')) }
    }
    else { [void]$sb.Append((RedMissing (T 'S6_4'))) }

    [void]$sb.Append((Note 'See the SVG map Password reset (SSPR)'))
    [void]$sb.Append((H2 (T 'L_AppRegs')))
    [void]$sb.Append((Par (T 'Exp_AppReg')))
    [void]$sb.Append((KpiCards 'AppRegistrations'))
    if ($apps.Count) {
        $expired = @($apps | Where-Object { $_.CredentialExpired -eq $true -or "$($_.CredentialExpired)" -eq 'True' }).Count
        [void]$sb.Append((Par ((T 'S7_1_body') -f $apps.Count, $appSingle, $appMulti, $expired)))
    }
    else { [void]$sb.Append((RedMissing (T 'L_AppRegs'))) }
    [void]$sb.Append((Par (T 'App_kpiRisk')))
    [void]$sb.Append((KpiTables '07'))
    [void]$sb.Append((H2 (T 'S7_2')))
    [void]$sb.Append((Par (T 'Exp_Enterprise')))
    [void]$sb.Append((Par (T 'Ent_p1')))
    [void]$sb.Append((KpiCards 'EnterpriseApps'))
    [void]$sb.Append((KpiTables '08'))

    [void]$sb.Append((H2 (T 'S_Limits')))
    [void]$sb.Append((KpiTables '10'))

    # ============ 9 Beroenden till andra system ============
    [void]$sb.Append((H1 (T 'CH9')))
    [void]$sb.Append((H2 (T 'CH9_1'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH9_2'))); [void]$sb.Append((Manual))

    # ============ 10 Licenser och avtal ============
    [void]$sb.Append((H1 (T 'CH10')))
    [void]$sb.Append((H2 (T 'S8_1')))
    if ($licenses.Count) { [void]$sb.Append((KpiTables '01')) }
    else { [void]$sb.Append((RedMissing (T 'S8_1'))) }

    [void]$sb.Append((H2 (T 'CH_LicShare')))
    [void]$sb.Append((KpiTables '02' 'tblUsersPerLicence'))

    [void]$sb.Append((H2 (T 'Lic_peruser_h')))
    [void]$sb.Append((Par (T 'Lic_peruser_p')))
    [void]$sb.Append((KpiTables '02' 'tblHolding', 'tblLicensedUsers'))

    [void]$sb.Append((H2 (T 'Lic_dept_h')))
    [void]$sb.Append((Par (T 'Lic_dept_p')))
    [void]$sb.Append((KpiTables '03'))

    [void]$sb.Append((H2 (T 'Lic_office_h')))
    [void]$sb.Append((Par (T 'Lic_office_p')))
    [void]$sb.Append((KpiTables '04'))

    # ============ 11 Certifikat ============
    [void]$sb.Append((H1 (T 'CH11')))
    $fedDomains = @($domains | Where-Object { "$($_.Type)" -match 'Federat' })
    if ($fedDomains.Count) { $fedList = (($fedDomains | ForEach-Object { $_.Domain }) -join ', '); [void]$sb.Append((Par ((T 'S11_fed') -f $fedList))) }
    else { [void]$sb.Append((GreyPar 'S11_none')) }
    [void]$sb.Append((H2 (T 'CH11_1'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH11_2'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH11_3'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH11_4'))); [void]$sb.Append((Manual))

    # ============ 12 Användarkonton, systemkonton och lösenord ============
    [void]$sb.Append((H1 (T 'CH12')))
    [void]$sb.Append((H2 (T 'CH12_1'))); [void]$sb.Append((Manual))

    # ============ 13 Behörighetsgrupper (RBAC) ============
    [void]$sb.Append((H1 (T 'CH13')))
    if ($rbac.Count) { [void]$sb.Append((Par ((T 'S5_3_body') -f $rbacActive, $rbacEligible))) }
    else { [void]$sb.Append((RedMissing (T 'CH13'))) }

    # ============ 14 Säkerhet ============
    [void]$sb.Append((H1 (T 'CH14')))
    [void]$sb.Append((H2 (T 'CH14_1'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH14_2'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH14_3'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH14_4'))); [void]$sb.Append((Manual))

    # ============ 15 Övervakning ============
    [void]$sb.Append((H1 (T 'CH15')))
    [void]$sb.Append((GreyPar 'S9_body'))

    # ============ 16 Logghantering ============
    [void]$sb.Append((H1 (T 'CH16')))
    [void]$sb.Append((H2 (T 'CH16_1'))); [void]$sb.Append((Manual))

    # ============ 17 Backup och återläsning ============
    [void]$sb.Append((H1 (T 'CH17')))
    [void]$sb.Append((H2 (T 'CH17_1'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH17_2'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH17_3'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH17_4'))); [void]$sb.Append((Manual))
    [void]$sb.Append((H2 (T 'CH17_5'))); [void]$sb.Append((Manual))

    # ============ 18 Överlämning och godkännande ============
    [void]$sb.Append((H1 (T 'CH18')))
    [void]$sb.Append((Manual))

    $sectPr = "<w:sectPr><w:footerReference w:type='default' r:id='rId3'/><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1417' w:right='1417' w:bottom='1417' w:left='1417' w:header='708' w:footer='708' w:gutter='0'/><w:titlePg/></w:sectPr>"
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
    $ftrClass = '<w:tr>' + (FtrCell $fw[0] (T 'Cover_Class') $true) + "<w:tc><w:tcPr><w:tcW w:w='$restW' w:type='dxa'/><w:gridSpan w:val='4'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr></w:p></w:tc>" + '</w:tr>'
    $footerTbl = "<w:tbl><w:tblPr><w:tblW w:w='$(($fw|Measure-Object -Sum).Sum)' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='BFBFBF'/><w:bottom w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideH w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideV w:val='single' w:sz='4' w:color='BFBFBF'/></w:tblBorders></w:tblPr><w:tblGrid>$ftrGrid</w:tblGrid>$ftrHead$ftrVal$ftrClass</w:tbl>"
    $footerXml = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:ftr xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`">$footerTbl</w:ftr>"

    $contentTypes = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Default Extension="jpeg" ContentType="image/jpeg"/><Default Extension="svg" ContentType="image/svg+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>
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

    $wordDir = Join-Path $src 'Report\word'
    if (-not (Test-Path $wordDir)) { New-Item -ItemType Directory -Path $wordDir -Force | Out-Null }
    $stamp = Get-Date -Format 'yyyy-MM-dd_HH.mm.ss'
    $baseName = (($docId -replace '[\\/:*?"<>|]', ' ') -replace '\s+', ' ').Trim()
    if (-not $baseName) { $baseName = T 'DocIdDefault' }
    $out = Join-Path $wordDir "$baseName $stamp.docx"
    if (Test-Path $out) { Remove-Item -LiteralPath $out -Force }

    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [System.IO.Compression.ZipFile]::CreateFromDirectory($tmp, $out)
    Remove-Item -LiteralPath $tmp -Recurse -Force

    Write-Host "  Word report: $out" -ForegroundColor DarkGreen
    Write-Host ""
    if ($lang -eq 'sv') {
        Write-Host "  Nu är Word-filen klar, men allt kopieras inte över från Excel och SVG rakt in i Word." -ForegroundColor Yellow
        Write-Host "  Ta en titt på Word-filen och de andra filerna, och kopiera och klistra in diagram och bilder i systemdokumentationen." -ForegroundColor Yellow
    }
    else {
        Write-Host "  The Word file is ready, but not everything is copied over from Excel and SVG straight into Word." -ForegroundColor Yellow
        Write-Host "  Review the Word file and the other files, and copy and paste charts and images into the system documentation." -ForegroundColor Yellow
    }
    return $out
}
