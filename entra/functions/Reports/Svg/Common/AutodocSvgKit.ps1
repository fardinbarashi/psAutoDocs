<#
    Shared drawing kit for the SVG maps: one look for every map (navy header,
    white cards on a light grey page, bars instead of doughnuts, status colours
    with a text label, source in the footer). Every function appends SVG markup
    to a StringBuilder; the caller places things in pixels.

    Status colours (also used by Excel and Word):
      Bad  #A4262C   Warn #D9822B (text #9A5A12)   Good #1E7F4F
      Primary #0F6CBD   Light #8FB8E6   Neutral #9AA5B1
#>

$script:AdC = @{
    Navy = '#0B2545'; Primary = '#0F6CBD'; PrimaryDark = '#0B3D6E'; Light = '#8FB8E6'
    Page = '#F4F6F9'; Card = '#FFFFFF'; Line = '#E1E6EC'; LineSoft = '#F0F2F5'; Track = '#E9EDF2'
    Text = '#1B1F24'; Muted = '#5B6472'; HeadMuted = '#A9C4E6'; HeadSub = '#D5E2F2'
    Bad = '#A4262C'; Warn = '#D9822B'; WarnText = '#9A5A12'; Good = '#1E7F4F'; Neutral = '#9AA5B1'
    BadSoft = '#FDE7E9'; WarnSoft = '#FFF1DC'; GoodSoft = '#E3F1E8'; BlueSoft = '#E5F0FB'
}

# Opened on its own in a browser the map fills the window width (screen only, so
# printing to PDF and the PNG copies for Word keep the drawn size). Inside the HTML
# report the svg is not the root element and these rules do not apply.
$script:AdStyle = @'
<style><![CDATA[
@media screen { svg:root { width: 100%; height: auto; background: #F4F6F9; } }
a.adlink { cursor: pointer; }
a.adlink:hover > rect:first-of-type { stroke: #0F6CBD; stroke-width: 2; }
a.adlink:hover text { text-decoration: underline; }
.adf { cursor: pointer; }
.adf:hover > rect:first-of-type { stroke: #0F6CBD; stroke-width: 2; }
.adf.on > rect:first-of-type { stroke: #0F6CBD; stroke-width: 3; }
]]></style>
'@

# Click a summary card or a legend item ("adf") to show only the table rows ("adrow")
# with that key; click it again to show every row. Rows below move up so the
# shown rows stay together. Runs in a browser only; PDF and Word copies are static.
$script:AdFilterScript = @'
<script><![CDATA[
(function () {
  var s = document.currentScript, svg = (s && s.ownerSVGElement) || document.documentElement, act = {};
  function each(sel, fn) { Array.prototype.forEach.call(svg.querySelectorAll(sel), fn); }
  function apply(g) {
    var k = act[g] || '', y0 = null, shown = 0, total = 0, first = null;
    each('g.adrow', function (r) {
      if (r.getAttribute('data-g') !== g) { return; }
      total++;
      var y = parseFloat(r.getAttribute('data-y')), h = parseFloat(r.getAttribute('data-h'));
      if (y0 === null) { y0 = y; }
      var on = !k || (' ' + (r.getAttribute('data-k') || '') + ' ').indexOf(' ' + k + ' ') >= 0;
      r.style.display = on ? '' : 'none';
      if (on) {
        r.setAttribute('transform', 'translate(0,' + (y0 + shown * h - y) + ')');
        var st = r.querySelector('.adst'); if (st) { st.setAttribute('fill', shown % 2 ? '#F6F8FA' : 'transparent'); }
        if (!first) { first = r; }
        shown++;
      }
    });
    each('.adf', function (f) { if (f.getAttribute('data-g') === g) { f.classList.toggle('on', !!k && f.getAttribute('data-k') === k); } });
    each('text.adinfo', function (t) {
      if (t.getAttribute('data-g') !== g) { return; }
      t.textContent = k ? ('Showing ' + shown + ' of ' + total + ' rows - click the same box again to show all') : t.getAttribute('data-d');
    });
    return first;
  }
  each('.adf', function (f) {
    f.addEventListener('click', function () {
      var g = f.getAttribute('data-g'), k = f.getAttribute('data-k');
      act[g] = (k === '*' || act[g] === k) ? '' : k;
      var first = apply(g);
      if (first && first.getBoundingClientRect) {
        var b = first.getBoundingClientRect();
        if (b.top < 0 || b.top > window.innerHeight - 60) { first.scrollIntoView({ block: 'center', behavior: 'smooth' }); }
      }
    });
  });
})();
]]></script>
'@

function Open-AdLink($sb, [string]$MapFile, [string]$Tip = '') {
    # a link to another map ($MapFile = its file name without the timestamp);
    # Set-AdMapLinks fills in the address once every map is saved
    [void]$sb.AppendLine("<a class='adlink' data-map='$(ConvertTo-AdXml $MapFile)'>")
    if ($Tip) { [void]$sb.AppendLine("<title>$(ConvertTo-AdXml $Tip)</title>") }
}

function Close-AdLink($sb) { [void]$sb.AppendLine('</a>') }

function Open-AdFilter($sb, [string]$Group, [string]$Key, [string]$Tip = 'Click to show only these rows - click again to show all') {
    # a clickable summary card or legend item; Key '*' shows every row
    [void]$sb.AppendLine("<g class='adf' data-g='$Group' data-k='$Key'><title>$(ConvertTo-AdXml $Tip)</title>")
}

function Close-AdFilter($sb) { [void]$sb.AppendLine('</g>') }

function Open-AdRow($sb, [string]$Group, [string]$Keys, [double]$y, [double]$h) {
    [void]$sb.AppendLine("<g class='adrow' data-g='$Group' data-k='$(ConvertTo-AdXml $Keys)' data-y='$([math]::Round($y,1))' data-h='$([math]::Round($h,1))'>")
}

function Close-AdRow($sb) { [void]$sb.AppendLine('</g>') }

function Add-AdStripe($sb, [double]$x, [double]$y, [double]$w, [double]$h, [bool]$Odd) {
    # row background that the filter script recolours when rows are hidden
    [void]$sb.AppendLine("<rect class='adst' x='$([math]::Round($x,1))' y='$([math]::Round($y,1))' width='$([math]::Round($w,1))' height='$([math]::Round($h,1))' fill='$(if ($Odd) { '#F6F8FA' } else { 'transparent' })'/>")
}

function Add-AdFilterInfo($sb, [double]$x, [double]$y, [string]$Group, [string]$Text, [string]$Anchor = 'end') {
    $t = ConvertTo-AdXml $Text
    [void]$sb.AppendLine("<text class='adinfo' data-g='$Group' data-d='$t' x='$([math]::Round($x,1))' y='$([math]::Round($y,1))' font-size='12' fill='$($script:AdC.Muted)' text-anchor='$Anchor'>$t</text>")
}

function Add-AdLegendFilter($sb, [double]$x, [double]$y, [string]$Group, [string]$Key, [string]$Label, [string]$Color, [double]$w) {
    # one legend item (square + label) that filters the table; $y is the text baseline
    Open-AdFilter $sb $Group $Key
    Add-AdRect $sb ($x - 6) ($y - 17) $w 24 'transparent' 5
    Add-AdRect $sb $x ($y - 10) 12 12 $Color 3
    Add-AdText $sb ($x + 18) $y $Label 13 $script:AdC.Muted
    Close-AdFilter $sb
}

function Add-AdColumnHeads($sb, [double]$x0, [double]$Top, [double]$cellW, $Names, [double]$Size = 12, [int]$Max = 26) {
    <# Column names of a heat map, turned 35 degrees so long names do not run into
       each other. Drawn from $Top down; returns the height used (the names end
       just above Top + height, where the first row can start). #>
    $longest = 0
    foreach ($nm in @($Names)) { $longest = [math]::Max($longest, (Limit-AdText "$nm" $Max).Length) }
    $h = [math]::Ceiling($longest * $Size * 0.6 * 0.574) + 14   # sin(35°) of the longest name, plus the baseline gap
    $by = [math]::Round($Top + $h - 6, 1)
    for ($j = 0; $j -lt @($Names).Count; $j++) {
        $name = "$(@($Names)[$j])"; $t = Limit-AdText $name $Max
        $cx = [math]::Round($x0 + $j * $cellW + $cellW / 2 - 4, 1)
        [void]$sb.AppendLine("<text x='$cx' y='$by' font-size='$Size' font-weight='700' fill='$($script:AdC.Muted)' transform='rotate(-35 $cx $by)'><title>$(ConvertTo-AdXml $name)</title>$(ConvertTo-AdXml $t)</text>")
    }
    $h
}

function Set-AdMapLinks([string]$SvgDir) {
    <# Points every link between maps at the current file of the target map (the
       file names carry a timestamp, so this runs after all maps are saved). #>
    $stampRx = ' \d{4}-\d{2}-\d{2}_\d{2}\.\d{2}\.\d{2}$'
    $files = @(Get-ChildItem -Path $SvgDir -Filter '*.svg' -ErrorAction SilentlyContinue)
    $byName = @{}
    foreach ($fi in ($files | Sort-Object LastWriteTime)) { $byName[($fi.BaseName -replace $stampRx, '')] = $fi.Name }
    foreach ($fi in $files) {
        try {
            $text = [System.IO.File]::ReadAllText($fi.FullName)
            if ($text -notmatch "class='adlink'") { continue }
            $new = [regex]::Replace($text, "<a class='adlink' data-map='([^']*)'(?: href='[^']*')?>", [System.Text.RegularExpressions.MatchEvaluator]{
                    param($mm)
                    $key = [System.Net.WebUtility]::HtmlDecode($mm.Groups[1].Value)
                    if ($byName.ContainsKey($key)) { "<a class='adlink' data-map='$($mm.Groups[1].Value)' href='$([uri]::EscapeDataString($byName[$key]))'>" } else { $mm.Value }
                })
            if ($new -ne $text) { [System.IO.File]::WriteAllText($fi.FullName, $new, [System.Text.UTF8Encoding]::new($false)) }
        }
        catch { Write-Host "  Could not set the map links in $($fi.Name): $($_.Exception.Message)" -ForegroundColor DarkYellow }
    }
}

function ConvertTo-AdXml([string]$t) { [System.Security.SecurityElement]::Escape("$t") }

function Format-AdNum($n) {
    if ($null -eq $n -or "$n" -eq '') { return '0' }
    $d = 0.0
    if ([double]::TryParse("$n", [System.Globalization.NumberStyles]::Any, [System.Globalization.CultureInfo]::InvariantCulture, [ref]$d)) {
        return $d.ToString('N0', [System.Globalization.CultureInfo]::InvariantCulture)
    }
    "$n"
}

function Format-AdPct([double]$part, [double]$whole, [int]$decimals = 0) {
    if ($whole -le 0) { return '0%' }
    ([math]::Round(100 * $part / $whole, $decimals)).ToString([System.Globalization.CultureInfo]::InvariantCulture) + '%'
}

function Limit-AdText([string]$t, [int]$max) {
    $t = "$t"
    if ($max -gt 1 -and $t.Length -gt $max) { return $t.Substring(0, $max - 1) + '…' }
    $t
}

function Get-AdProductName([string]$Sku) {
    <# Friendly product name for a SKU part number: Microsoft's licensing reference
       CSV in the cache when it is there (downloaded by the collection), else a
       short built-in list, else the SKU code itself. #>
    if (-not $script:AdSkuNames) {
        $script:AdSkuNames = @{
            ENTERPRISEPACK = 'Office 365 E3'; ENTERPRISEPREMIUM = 'Office 365 E5'; SPE_E3 = 'Microsoft 365 E3'; SPE_E5 = 'Microsoft 365 E5'
            EMS = 'Enterprise Mobility + Security E3'; EMSPREMIUM = 'Enterprise Mobility + Security E5'; POWER_BI_PRO = 'Power BI Pro'
            VISIOCLIENT = 'Visio Plan 2'; PROJECTPROFESSIONAL = 'Project Plan 3'; MCOMEETADV = 'Microsoft 365 Audio Conferencing'
            Microsoft_365_Copilot = 'Microsoft 365 Copilot'; WIN10_VDA_E5 = 'Windows 10/11 Enterprise E5'; TEAMS_EXPLORATORY = 'Microsoft Teams Exploratory'; FLOW_FREE = 'Microsoft Power Automate Free'; STREAM = 'Microsoft Stream'
        }
        try {
            $csv = Join-Path (Split-Path (Split-Path (Split-Path (Split-Path $PSScriptRoot -Parent) -Parent) -Parent) -Parent) 'files\cache\ms-licensing-reference.csv'
            if (-not (Test-Path $csv) -and $script:AdEntraRoot) { $csv = Join-Path $script:AdEntraRoot 'files\cache\ms-licensing-reference.csv' }
            if (Test-Path $csv) {
                foreach ($r in (Import-Csv -Path $csv)) { if ($r.String_Id -and $r.Product_Display_Name -and -not $script:AdSkuNames.ContainsKey($r.String_Id)) { $script:AdSkuNames[$r.String_Id] = "$($r.Product_Display_Name)" } }
            }
        } catch { }
    }
    if ($script:AdSkuNames.ContainsKey("$Sku")) { return $script:AdSkuNames["$Sku"] }
    "$Sku"
}

function Get-AdTenantInfo([string]$SourceFolder) {
    $t = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'TenantInformation') | Select-Object -First 1
    $envLabel = ("$(Get-TenantHybridLabel -Tenant $t)" -replace '^Environment:\s*', '')
    [pscustomobject]@{
        Name   = $(if ($t -and $t.TenantName) { "$($t.TenantName)" } else { 'Microsoft Entra ID' })
        Domain = $(if ($t) { "$($t.PrimaryDomain)" } else { '' })
        Env    = $envLabel
        Id     = $(if ($t) { "$($t.TenantId)" } else { '' })
        Date   = (Get-Date -Format 'yyyy-MM-dd')
    }
}

function Start-AdSvg([int]$W, [int]$H = 0) {
    # with $H = 0 the height is filled in by Complete-AdMap once the content is known
    $hs = if ($H -gt 0) { "$H" } else { '__ADH__' }
    $sb = [System.Text.StringBuilder]::new()
    [void]$sb.AppendLine("<svg xmlns='http://www.w3.org/2000/svg' width='$W' height='$hs' viewBox='0 0 $W $hs' font-family='Segoe UI, Inter, Arial, sans-serif'>")
    [void]$sb.AppendLine($script:AdStyle)
    [void]$sb.AppendLine("<rect x='0' y='0' width='$W' height='$hs' fill='$($script:AdC.Page)'/>")
    $sb
}

function New-AdMap {
    <# Starts a map page: background and the navy header. Returns the drawing state. #>
    param($Facts, [string]$Area, [string]$Sub, [int]$W = 1400, [string]$Product = 'Microsoft Entra ID')
    $sb = Start-AdSvg $W
    $t = $Facts.Tenant
    Add-AdHeader $sb $W "$Product · $Area" $t.Name $Sub "Generated $($t.Date)"
    [pscustomobject]@{ Sb = $sb; W = $W; X = 48; Inner = $W - 96; Y = 190; Facts = $Facts }
}

function Complete-AdMap {
    <# Adds the footer, sets the page height and saves the map. Returns the file path. #>
    param($Map, [double]$Bottom, [string]$Source, [string]$MapLabel, [string]$FileName, [string]$RemovePattern, [string]$SourceFolder)
    $H = [int][math]::Ceiling($Bottom + 64)
    $exp = $Map.Facts.Tenant.ExportDate
    $srcText = if ($Source -eq 'Autodoc export') { "Source: Autodoc export $exp" } else { "Source: $Source · Autodoc export $exp" }
    if (-not $script:AdAppVersion) {
        # the program version from Config\Version.json (Svg\Common -> Svg -> Reports -> Functions -> Entra -> root)
        $script:AdAppVersion = '2.0'
        try {
            $root = $PSScriptRoot; foreach ($i in 1..5) { $root = Split-Path $root }
            $vj = Get-Content -LiteralPath (Join-Path (Join-Path $root 'Config') 'Version.json') -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json
            if ("$($vj.version)") { $script:AdAppVersion = "$($vj.version)" }
        }
        catch { Write-Host "  Version.json not read, the map footer shows version $($script:AdAppVersion): $($_.Exception.Message)" -ForegroundColor DarkGray }
    }
    Add-AdFooter $Map.Sb $Map.W $H $srcText "Autodoc $($script:AdAppVersion) · $MapLabel"
    # only earlier copies of this map: "<name> <timestamp>.svg" (a looser pattern such as
    # *Domains* would also catch "Users (types, domains, ...)")
    $RemovePattern = "$FileName 2*.svg"
    if ($Map.Sb.ToString().Contains("class='adf'")) { [void]$Map.Sb.AppendLine($script:AdFilterScript) }
    $text = $Map.Sb.ToString().Replace('__ADH__', "$H")
    $sb2 = [System.Text.StringBuilder]::new($text)
    Save-AdSvg $sb2 $SourceFolder $FileName $RemovePattern
}

function Add-AdPanelTitle($sb, [double]$x, [double]$y, [string]$Title, [string]$Right = '', [double]$w = 0) {
    Add-AdText $sb $x $y $Title 16 '' '700'
    if ($Right -and $w -gt 0) { Add-AdText $sb ($x + $w) $y $Right 12 $script:AdC.Muted 'normal' 'end' }
}

function Add-AdTable {
    <#
        Draws a table. $Cols: @(@{ H = 'Header'; W = 200; A = 'start'|'end'|'middle' }, ...)
        $Rows: arrays of cells; a cell is a string or @{ T = text; C = colour; B = $true; Tag = fill; I = indent in px }.
        Returns the y below the table.
    #>
    param($sb, [double]$x, [double]$y, $Cols, $Rows, [double]$RowH = 34, [double]$FontSize = 13, [switch]$NoHeader,
          [string]$FilterGroup = '', $RowKeys = $null)   # $RowKeys: one string of keys per row, for Open-AdFilter
    # a single row arrives unrolled (its cells instead of one row): wrap it again
    $rl = @($Rows)
    if ($rl.Count -and -not ($rl[0] -is [System.Collections.IList])) { $Rows = @(, $rl) }
    $w = 0; foreach ($c in $Cols) { $w += $c.W }
    if (-not $NoHeader) {
        Add-AdRect $sb $x $y $w 32 $script:AdC.Navy 4
        $cx = $x
        foreach ($c in $Cols) {
            $tx = switch ($c.A) { 'end' { $cx + $c.W - 12 } 'middle' { $cx + $c.W / 2 } default { $cx + 12 } }
            Add-AdText $sb $tx ($y + 21) $c.H 12 '#FFFFFF' '600' $(if ($c.A) { $c.A } else { 'start' }) ([int](($c.W - 12) / 7))
            $cx += $c.W
        }
        $y += 32
    }
    $i = 0
    foreach ($r in $Rows) {
        if ($FilterGroup) {
            Open-AdRow $sb $FilterGroup $(if ($RowKeys -and $i -lt @($RowKeys).Count) { "$(@($RowKeys)[$i])" } else { '' }) $y $RowH
            Add-AdStripe $sb $x $y $w $RowH ($i % 2 -eq 1)
        }
        elseif ($i % 2 -eq 1) { Add-AdRect $sb $x $y $w $RowH '#F6F8FA' }
        $cx = $x; $j = 0
        foreach ($c in $Cols) {
            $cell = if ($j -lt @($r).Count) { @($r)[$j] } else { '' }
            $txt = ''; $col = ''; $bold = 'normal'; $tag = ''; $ind = 0
            if ($cell -is [hashtable]) { $txt = "$($cell.T)"; $col = "$($cell.C)"; if ($cell.B) { $bold = '600' }; $tag = "$($cell.Tag)"; if ($cell.I) { $ind = [double]$cell.I } } else { $txt = "$cell" }
            $al = if ($c.A) { $c.A } else { 'start' }
            $max = [int](($c.W - 20) / ($FontSize * 0.55))
            if ($tag) {
                $tw = [math]::Min($c.W - 20, [math]::Round($txt.Length * 6.6 + 14))
                $tx0 = if ($al -eq 'end') { $cx + $c.W - 12 - $tw } elseif ($al -eq 'middle') { $cx + ($c.W - $tw) / 2 } else { $cx + 12 }
                [void](Add-AdTag $sb $tx0 ($y + ($RowH - 18) / 2) $txt $tag $(if ($col) { $col } else { '#FFFFFF' }) $tw)
            }
            else {
                $tx = switch ($al) { 'end' { $cx + $c.W - 12 } 'middle' { $cx + $c.W / 2 } default { $cx + 12 + $ind } }
                Add-AdText $sb $tx ($y + $RowH / 2 + $FontSize * 0.36) $txt $FontSize $col $bold $al $(if ($ind) { [int](($c.W - 20 - $ind) / ($FontSize * 0.55)) } else { $max })
            }
            $cx += $c.W; $j++
        }
        [void]$sb.AppendLine("<line x1='$x' y1='$([math]::Round($y + $RowH,1))' x2='$($x + $w)' y2='$([math]::Round($y + $RowH,1))' stroke='$($script:AdC.Line)' stroke-width='1'/>")
        if ($FilterGroup) { Close-AdRow $sb }
        $y += $RowH; $i++
    }
    $y
}

function Add-AdIcon($sb, [double]$x, [double]$y, [double]$size, $Icon, [string]$Fill = '') {
    # a rounded square, with the Azure icon inside when one is available
    if (-not $Fill) { $Fill = $script:AdC.BlueSoft }
    Add-AdRect $sb $x $y $size $size $Fill 8
    if ($Icon -and $Icon.Base64) {
        $p = [math]::Round($size * 0.18, 1); $s = $size - 2 * $p
        [void]$sb.AppendLine("<image x='$([math]::Round($x + $p,1))' y='$([math]::Round($y + $p,1))' width='$s' height='$s' href='data:$($Icon.Mime);base64,$($Icon.Base64)'/>")
    }
}

function Add-AdNote($sb, [double]$x, [double]$y, [double]$w, [string]$Title, [string]$Text, [string]$Accent = '') {
    # a fact box: coloured bar on the left, bold title and up to three wrapped lines. Returns its height.
    if (-not $Accent) { $Accent = $script:AdC.Primary }
    $lines = @(Split-AdText $Text ([int](($w - 40) / 7)))
    if ($lines.Count -gt 4) { $lines = $lines[0..3]; $lines[3] = "$($lines[3]) …" }
    $h = 44 + 19 * $lines.Count
    Add-AdCard $sb $x $y $w $h
    Add-AdRect $sb $x $y 5 $h $Accent 2
    Add-AdText $sb ($x + 20) ($y + 27) $Title 14 '' '700'
    $ly = $y + 48
    foreach ($l in $lines) { Add-AdText $sb ($x + 20) $ly $l 13 $script:AdC.Muted; $ly += 19 }
    $h
}

function Split-AdText([string]$Text, [int]$Max) {
    $out = @(); $cur = ''
    foreach ($word in ("$Text" -split '\s+')) {
        if (-not $word) { continue }
        if (($cur.Length + $word.Length + 1) -gt $Max -and $cur) { $out += $cur; $cur = $word } else { $cur = if ($cur) { "$cur $word" } else { $word } }
    }
    if ($cur) { $out += $cur }
    $out
}

function Add-AdText($sb, [double]$x, [double]$y, [string]$text, [double]$size = 13, [string]$color = '', [string]$weight = 'normal', [string]$anchor = 'start', [int]$max = 0) {
    if (-not $color) { $color = $script:AdC.Text }
    # translated before it is shortened, so a longer Swedish text still fits its space
    $text = ConvertTo-AdLang $text
    $t = if ($max -gt 0) { Limit-AdText $text $max } else { $text }
    [void]$sb.AppendLine("<text x='$([math]::Round($x,1))' y='$([math]::Round($y,1))' font-size='$size' font-weight='$weight' fill='$color' text-anchor='$anchor'>$(ConvertTo-AdXml $t)</text>")
}

function Add-AdRect($sb, [double]$x, [double]$y, [double]$w, [double]$h, [string]$fill, [double]$rx = 0, [string]$stroke = '') {
    $s = if ($stroke) { " stroke='$stroke'" } else { '' }
    [void]$sb.AppendLine("<rect x='$([math]::Round($x,1))' y='$([math]::Round($y,1))' width='$([math]::Max(0,[math]::Round($w,1)))' height='$([math]::Max(0,[math]::Round($h,1)))' rx='$rx' fill='$fill'$s/>")
}

function Add-AdHeader($sb, [int]$W, [string]$Eyebrow, [string]$Title, [string]$Sub, [string]$Right = '', [int]$H = 150) {
    # the group lets the HTML report swap this header for a compact title bar (ConvertTo-AdHtmlMapSvg)
    [void]$sb.AppendLine("<g class='adhead' data-h='$H'>")
    Add-AdRect $sb 0 0 $W $H $script:AdC.Navy
    Add-AdText $sb 48 46 $Eyebrow.ToUpperInvariant() 12 $script:AdC.HeadMuted '600'
    Add-AdText $sb 48 86 $Title 30 '#FFFFFF' '700'
    Add-AdText $sb 48 116 $Sub 14 $script:AdC.HeadSub
    if ($Right) { Add-AdText $sb ($W - 48) 116 $Right 13 $script:AdC.HeadSub 'normal' 'end' }
    [void]$sb.AppendLine('</g>')
}

function ConvertTo-AdHtmlMapSvg {
    <#
        For maps shown inside the HTML report: the page header already shows the
        tenant, the environment and the date, so the map's own header is replaced
        by a compact title bar with the map title (e.g. MICROSOFT ENTRA ID ·
        OVERVIEW) in large bold text. The map body is not moved: the top of the
        picture is cut away with the viewBox.
    #>
    param([string]$Svg)
    $m = [regex]::Match($Svg, "(?s)<g class='adhead' data-h='(\d+)'>(.*?)</g>")
    if (-not $m.Success) { return $Svg }
    $h = [int]$m.Groups[1].Value
    $t = [regex]::Match($m.Groups[2].Value, "(?s)<text\b[^>]*>(.*?)</text>")
    $title = if ($t.Success) { $t.Groups[1].Value } else { '' }
    $root = [regex]::Match($Svg, "<svg\b[^>]*>")
    if (-not $root.Success) { return $Svg }
    $wM = [regex]::Match($root.Value, "\swidth='([\d.]+)'"); $hM = [regex]::Match($root.Value, "\sheight='([\d.]+)'")
    if (-not $wM.Success -or -not $hM.Success) { return $Svg }
    $w = [double]::Parse($wM.Groups[1].Value, [cultureinfo]::InvariantCulture); $total = [double]::Parse($hM.Groups[1].Value, [cultureinfo]::InvariantCulture)
    $bar = 64; $cut = $h - $bar; $newH = $total - $cut
    $inv = [cultureinfo]::InvariantCulture
    $head = "<g class='adhead'><rect x='0' y='$cut' width='$($w.ToString($inv))' height='$bar' fill='$($script:AdC.Navy)'/>" +
        "<text x='48' y='$($cut + 41)' font-size='22' font-weight='700' fill='#FFFFFF' text-anchor='start' letter-spacing='0.5'>$title</text></g>"
    $newRoot = $root.Value -replace "\sheight='[\d.]+'", " height='$($newH.ToString($inv))'" -replace "\sviewBox='[^']*'", " viewBox='0 $cut $($w.ToString($inv)) $($newH.ToString($inv))'"
    $Svg = $Svg.Substring(0, $m.Index) + $head + $Svg.Substring($m.Index + $m.Length)
    return $Svg.Substring(0, $root.Index) + $newRoot + $Svg.Substring($root.Index + $root.Length)
}

function Add-AdCard($sb, [double]$x, [double]$y, [double]$w, [double]$h, [string]$fill = '') {
    if (-not $fill) { $fill = $script:AdC.Card }
    Add-AdRect $sb $x $y $w $h $fill 10 $script:AdC.Line
}

function Add-AdBar($sb, [double]$x, [double]$y, [double]$w, [double]$h, [double]$pct, [string]$color = '', [string]$track = '') {
    if (-not $color) { $color = $script:AdC.Primary }; if (-not $track) { $track = $script:AdC.Track }
    $r = [math]::Round($h / 2, 1)
    Add-AdRect $sb $x $y $w $h $track $r
    $p = [math]::Max(0, [math]::Min(100, $pct))
    if ($p -gt 0) { Add-AdRect $sb $x $y ([math]::Max($h, $w * $p / 100)) $h $color $r }
}

function Add-AdKpi($sb, [double]$x, [double]$y, [double]$w, [double]$h, [string]$Label, [string]$Value, [string]$Sub = '', [string]$ValueColor = '', $BarPct = $null, [string]$BarColor = '') {
    Add-AdCard $sb $x $y $w $h
    Add-AdText $sb ($x + 20) ($y + 30) $Label 13 $script:AdC.Muted '600' 'start' ([int]($w / 7))
    Add-AdText $sb ($x + 20) ($y + 70) $Value 32 $(if ($ValueColor) { $ValueColor } else { $script:AdC.Text }) '700'
    if ($Sub) { Add-AdText $sb ($x + 20) ($y + 94) $Sub 12 $script:AdC.Muted 'normal' 'start' ([int]($w / 6.3)) }
    if ($null -ne $BarPct) { Add-AdBar $sb ($x + 20) ($y + $h - 22) ($w - 40) 8 $BarPct $BarColor }
}

function Add-AdBarRow($sb, [double]$x, [double]$y, [double]$w, [string]$Label, [string]$Value, [double]$Pct, [string]$Color = '', [int]$BarH = 10) {
    # label left and value right on one line, the bar under them; takes about 34 px
    Add-AdText $sb $x ($y + 13) $Label 13 '' 'normal' 'start' ([int](($w - 90) / 7))
    Add-AdText $sb ($x + $w) ($y + 13) $Value 13 '' '600' 'end'
    Add-AdBar $sb $x ($y + 20) $w $BarH $Pct $Color
}

function Add-AdStacked($sb, [double]$x, [double]$y, [double]$w, [double]$h, $Segments) {
    # Segments: @(@{ V = <number>; C = <colour> }, ...) drawn left to right
    $total = 0.0; foreach ($s in $Segments) { $total += [double]$s.V }
    Add-AdRect $sb $x $y $w $h $script:AdC.Track 6
    if ($total -le 0) { return }
    $cx = $x
    foreach ($s in $Segments) {
        $sw = $w * [double]$s.V / $total
        if ($sw -le 0) { continue }
        Add-AdRect $sb $cx $y ([math]::Max(2, $sw - 2)) $h $s.C 3
        $cx += $sw
    }
}

function Add-AdLegendRow($sb, [double]$x, [double]$y, [double]$w, [string]$Color, [string]$Label, [string]$Value) {
    Add-AdRect $sb $x ($y + 2) 10 10 $Color 2
    Add-AdText $sb ($x + 18) ($y + 12) $Label 13 '' 'normal' 'start' ([int](($w - 80) / 7))
    Add-AdText $sb ($x + $w) ($y + 12) $Value 13 '' '600' 'end'
}

function Add-AdChip($sb, [double]$x, [double]$y, [string]$Text, [string]$Fill, [string]$Color, [double]$Size = 13) {
    # returns the chip width so chips can be laid out in a row
    $w = [math]::Round($Text.Length * $Size * 0.56 + 28)
    Add-AdRect $sb $x $y $w ($Size + 18) $Fill (($Size + 18) / 2)
    Add-AdText $sb ($x + 14) ($y + $Size + 4) $Text $Size $Color '600'
    $w
}

function Add-AdTag($sb, [double]$x, [double]$y, [string]$Text, [string]$Fill, [string]$Color, [double]$w = 0) {
    if ($w -le 0) { $w = [math]::Round($Text.Length * 6.6 + 12) }
    Add-AdRect $sb $x $y $w 18 $Fill 3
    Add-AdText $sb ($x + $w / 2) ($y + 13) $Text 10 $Color '700' 'middle'
    $w
}

function Add-AdFooter($sb, [int]$W, [int]$H, [string]$Left, [string]$Right) {
    Add-AdText $sb 48 ($H - 24) $Left 12 $script:AdC.Muted 'normal' 'start' 130
    Add-AdText $sb ($W - 48) ($H - 24) $Right 12 $script:AdC.Muted 'normal' 'end'
}

function Get-AdHeatColor([double]$t) {
    # t = 0..1 -> light to dark blue; returns @(fill, text)
    if ($t -ge 0.8) { return @('#0F6CBD', '#FFFFFF') }
    if ($t -ge 0.6) { return @('#3F8AD1', '#FFFFFF') }
    if ($t -ge 0.4) { return @('#7FB0E3', '#1B1F24') }
    if ($t -ge 0.2) { return @('#B9D4F0', '#1B1F24') }
    @('#EAF2FB', '#1B1F24')
}

function Get-AdStatusColor([double]$pctUsed) {
    # usage bars: one colour for every value - the maps describe, they do not rate
    $script:AdC.Primary
}

function Add-AdSummaryCard {
    <#
        A dashboard card: title and total on top, up to four legend rows, and a
        one-line note at the bottom. $Rows: @(@{ L = label; V = value; C = colour }, ...)
    #>
    param($sb, [double]$x, [double]$y, [double]$w, [double]$h, [string]$Title, [string]$Total, $Rows, [string]$Note = '', [string]$NoteColor = '')
    Add-AdCard $sb $x $y $w $h
    Add-AdText $sb ($x + 20) ($y + 32) $Title 15 '' '700' 'start' ([int](($w - 110) / 8))
    if ($Total) { Add-AdText $sb ($x + $w - 20) ($y + 34) $Total 24 '' '700' 'end' }
    $segs = @($Rows | Where-Object { $_.C } | ForEach-Object { @{ V = [double]("0$($_.N)"); C = $_.C } })
    $ry = $y + 52
    if ($segs.Count -gt 1 -and (($segs | ForEach-Object { $_.V } | Measure-Object -Sum).Sum) -gt 0) { Add-AdStacked $sb ($x + 20) $ry ($w - 40) 10 $segs; $ry += 24 } else { $ry += 6 }
    foreach ($r in @($Rows)) { Add-AdLegendRow $sb ($x + 20) $ry ($w - 40) $(if ($r.C) { $r.C } else { $script:AdC.Neutral }) $r.L $r.V; $ry += 24 }
    if ($Note) { Add-AdText $sb ($x + 20) ($y + $h - 18) $Note 12 $(if ($NoteColor) { $NoteColor } else { $script:AdC.Muted }) $(if ($NoteColor) { '600' } else { 'normal' }) 'start' ([int](($w - 40) / 6.4)) }
}

function Get-AdMfaColor([double]$pct) { if ($pct -lt 50) { $script:AdC.Bad } elseif ($pct -lt 80) { $script:AdC.Warn } else { $script:AdC.Good } }

function Save-AdSvg($sb, [string]$SourceFolder, [string]$Name, [string]$RemovePattern = '') {
    [void]$sb.AppendLine('</svg>')
    $svgDir = Join-Path $SourceFolder 'Report\svg'
    if (-not (Test-Path $svgDir)) { New-Item -Path $svgDir -ItemType Directory -Force | Out-Null }
    if ($RemovePattern) { Get-ChildItem -Path $svgDir -Filter $RemovePattern -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue }
    $stamp = Get-Date -Format 'yyyy-MM-dd_HH.mm.ss'
    $path = Join-Path $svgDir "$Name $stamp.svg"
    # the document language (Set-AdDocLanguage): the map text is translated when it is saved
    [System.IO.File]::WriteAllText($path, (Convert-AdSvgLang $sb.ToString()), [System.Text.UTF8Encoding]::new($false))
    Write-Host "  SVG: $Name" -ForegroundColor DarkGray
    $path
}

function ConvertTo-AdWordSvg {
    <#
        Makes a map SVG safe for Word (and other Office apps): removes scripts,
        styles and titles, unwraps links, and turns the embedded SVG icons
        (data:image/svg+xml) into plain groups, because Office does not draw
        SVG pictures nested inside an SVG. Ids inside each icon get their own
        prefix so the icons' gradients do not clash.
    #>
    param([Parameter(Mandatory)][string]$Svg)
    $svgNs = 'http://www.w3.org/2000/svg'
    $load = {
        param([string]$text)
        $x = New-Object System.Xml.XmlDocument
        $x.XmlResolver = $null
        $x.LoadXml(($text.TrimStart([char]0xFEFF) -replace '(?s)^\s*<\?xml.*?\?>', ''))
        $x
    }
    $doc = & $load $Svg
    foreach ($n in @($doc.SelectNodes("//*[local-name()='script' or local-name()='style' or local-name()='title']"))) { [void]$n.ParentNode.RemoveChild($n) }
    foreach ($a in @($doc.SelectNodes("//*[local-name()='a']"))) {
        $p = $a.ParentNode
        while ($a.FirstChild) { [void]$p.InsertBefore($a.FirstChild, $a) }
        [void]$p.RemoveChild($a)
    }
    $inv = [cultureinfo]::InvariantCulture
    $num = { param($v, $def) $d = 0.0; if ([double]::TryParse(("$v" -replace 'px$', ''), [System.Globalization.NumberStyles]::Float, $inv, [ref]$d)) { $d } else { $def } }
    $k = 0
    foreach ($img in @($doc.SelectNodes("//*[local-name()='image']"))) {
        $href = $img.GetAttribute('href'); if (-not $href) { $href = $img.GetAttribute('href', 'http://www.w3.org/1999/xlink') }
        if ($href -notmatch '^data:image/svg\+xml;base64,(.+)$') { continue }
        try { $icon = & $load ([System.Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($Matches[1]))) } catch { continue }
        $k++; $pre = "ic$($k)_"
        foreach ($e in @($icon.SelectNodes('//*'))) {
            foreach ($at in @($e.Attributes)) {
                if ($at.LocalName -eq 'id') { $at.Value = $pre + $at.Value }
                elseif ($at.Value -like '*url(#*') { $at.Value = $at.Value.Replace('url(#', "url(#$pre") }
                elseif ($at.LocalName -eq 'href' -and $at.Value.StartsWith('#')) { $at.Value = '#' + $pre + $at.Value.Substring(1) }
            }
        }
        $r = $icon.DocumentElement
        $x = & $num $img.GetAttribute('x') 0; $y = & $num $img.GetAttribute('y') 0
        $w = & $num $img.GetAttribute('width') 0; $h = & $num $img.GetAttribute('height') 0
        $vb = @("$($r.GetAttribute('viewBox'))" -split '[\s,]+' | Where-Object { $_ -ne '' })
        if ($vb.Count -eq 4) { $vx = & $num $vb[0] 0; $vy = & $num $vb[1] 0; $vw = & $num $vb[2] $w; $vh = & $num $vb[3] $h }
        else { $vx = 0; $vy = 0; $vw = & $num $r.GetAttribute('width') $w; $vh = & $num $r.GetAttribute('height') $h }
        if ($vw -le 0 -or $vh -le 0 -or $w -le 0 -or $h -le 0) { continue }
        $s = [math]::Min($w / $vw, $h / $vh)
        $tx = $x + ($w - $vw * $s) / 2 - $vx * $s; $ty = $y + ($h - $vh * $s) / 2 - $vy * $s
        $g = $doc.CreateElement('g', $svgNs)
        $g.SetAttribute('transform', ('translate({0} {1}) scale({2})' -f $tx.ToString($inv), $ty.ToString($inv), $s.ToString($inv)))
        foreach ($c in @($r.ChildNodes)) {
            if ($c.NodeType -ne [System.Xml.XmlNodeType]::Element -or $c.LocalName -eq 'title') { continue }
            [void]$g.AppendChild($doc.ImportNode($c, $true))
        }
        [void]$img.ParentNode.ReplaceChild($g, $img)
    }
    $doc.OuterXml
}

function New-AdPlainPng {
    <# Writes a small one-colour PNG (used as the fallback picture for an SVG in Word). #>
    param([Parameter(Mandatory)][string]$Path, [int]$Width = 400, [int]$Height = 250)
    Initialize-AdPdfNative
    [System.IO.File]::WriteAllBytes($Path, [AutodocPdf.DocxPdf]::PlainPng($Width, $Height, 0xF4, 0xF6, 0xF9))
}
