# Autodoc v1.0
function Build-EntraRecommendationMapSvg {
    <#
        Recommendations map in the same look as the other maps: navy header with
        the tenant, one figure per severity, then one card per area. The bar on
        the left of a card has the colour of the highest severity in the area;
        the card shows the count per severity and the proposals, each with its
        severity. Input is the object from Get-RecommendationData, so the map
        shows exactly what the Word and Excel files show.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Path
    )

    $cfg  = $Data.Config
    $lang = $Data.Language
    function TX($k) { $e = $cfg.Text[$k]; if ($e -and "$($e[$lang])") { "$($e[$lang])" } elseif ($e) { "$($e['en'])" } else { $k } }
    function AreaName($k) { $e = $cfg.Areas[$k]; if ($e -and "$($e[$lang])") { "$($e[$lang])" } else { $k } }

    $AC = $script:AdC
    # severity colours: strong for bars, figures and tags; text colour on the tag
    $sevColor = @{ CRITICAL = $AC.Bad; HIGH = '#D0571F'; MEDIUM = '#C98A0B'; INFO = '#6B7685'; OK = $AC.Good }
    $sevText  = @{ CRITICAL = $AC.Bad; HIGH = '#B4471A'; MEDIUM = '#8A6100'; INFO = $AC.Muted; OK = $AC.Good }
    $all = @($Data.Improvements)
    $sevOrder = @($Data.SevOrder)

    $W = 1400; $x0 = 48; $inner = $W - 96; $gap = 16
    $sb = Start-AdSvg $W
    $t = $Data.Tenant
    $title = if ("$($Data.Title)") { "$($Data.Title)" } else { TX 'Map_Title' }
    $tenantName = if ($t -and "$($t.TenantName)") { "$($t.TenantName)" } else { 'Microsoft Entra ID' }
    $sub = (@("$(TX 'Total') $($all.Count)") + @($sevOrder | ForEach-Object { "$(TX "Sev_$_") $(@($all | Where-Object Severity -eq $_).Count)" })) -join ' · '
    if ($t -and "$($t.PrimaryDomain)") { $sub = "$($t.PrimaryDomain) · $sub" }
    Add-AdHeader $sb $W $title $tenantName $sub "$(Get-Date -Format 'yyyy-MM-dd')"
    $y = 190

    # ---- one figure per severity ----
    $figs = @(@{ L = (TX 'Total'); V = $all.Count; C = '' }) + @($sevOrder | ForEach-Object { @{ L = (TX "Sev_$_"); V = @($all | Where-Object Severity -eq $_).Count; C = $sevColor[$_]; K = $_ } })
    $fw = ($inner - ($figs.Count - 1) * $gap) / $figs.Count
    for ($i = 0; $i -lt $figs.Count; $i++) {
        $fx = $x0 + $i * ($fw + $gap)
        Add-AdCard $sb $fx $y $fw 96
        if ($figs[$i].C) { Add-AdRect $sb $fx $y $fw 4 $figs[$i].C 2 }
        Add-AdText $sb ($fx + 20) ($y + 32) $figs[$i].L 13 $AC.Muted '600'
        Add-AdText $sb ($fx + 20) ($y + 74) "$($figs[$i].V)" 32 $(if ($figs[$i].C -and $figs[$i].V) { $sevText[$figs[$i].K] } else { $AC.Text }) '700'
    }
    $y += 96 + 28

    # areas whose data comes from another collection are left out when the export
    # does not have that data (an empty card would read as "nothing to fix")
    $exportFolder = $Path -replace '[\\/]Report[\\/]recommendations[\\/][^\\/]*$', ''
    $hasFile = { param($base) $j = Join-Path $exportFolder 'rawDataJson'; [bool]((Test-Path $j) -and @(Get-ChildItem -Path $j -Filter "$base*.json" -ErrorAction SilentlyContinue).Count) }
    $hasData = {
        param($area)
        switch -Regex ($area) {
            '^SecureScore$'        { return [bool]$Data.SecureScore }
            '^WorkloadIdentities$' { return [bool]$Data.Hunt }
            '^Exchange$'           { return (& $hasFile 'ExchangeOnline') }
            '^SharePoint$'         { return (& $hasFile 'SharePointSettings') }
            '^Teams$'              { return (& $hasFile 'TeamsSettings') }
            '^(ActiveDirectory|Ad[A-Z].*)$' { return [bool]$Data.AdScore }
            default                { return $true }
        }
    }
    $notCollected = [System.Collections.Generic.List[string]]::new()

    # ---- one card per area, in config order ----
    $cards = @(foreach ($area in $Data.AreaOrder) {
        $items = @($all | Where-Object { $_.Area -eq $area })
        if (-not $items.Count -and -not (& $hasData $area)) { $notCollected.Add((AreaName $area)); continue }
        $worst = 'OK'
        foreach ($s in $sevOrder) { if (@($items | Where-Object Severity -eq $s).Count) { $worst = $s; break } }
        [pscustomobject]@{ Area = $area; Name = (AreaName $area); Worst = $worst; Items = $items }
    })
    # one or two areas (a recommendation for one service): wider cards with every proposal
    $per = [math]::Max(1, [math]::Min(3, $cards.Count)); $cw = ($inner - ($per - 1) * $gap) / $per
    $maxItems = if ($cards.Count -le 2) { 40 } else { 6 }; $itemH = 26
    $itemCols = if ($per -eq 1) { 2 } else { 1 }
    $tagW = 74
    for ($r = 0; $r -lt [math]::Ceiling($cards.Count / $per); $r++) {
        $rowCards = @($cards | Select-Object -Skip ($r * $per) -First $per)
        $shown = (@($rowCards | ForEach-Object { [math]::Ceiling([math]::Min($maxItems, $_.Items.Count) / $itemCols) + $(if ($_.Items.Count -gt $maxItems) { 1 } else { 0 }) }) | Measure-Object -Maximum).Maximum
        $ch = 104 + [math]::Max(1, $shown) * $itemH
        for ($i = 0; $i -lt $rowCards.Count; $i++) {
            $c = $rowCards[$i]; $cx = $x0 + $i * ($cw + $gap)
            Add-AdCard $sb $cx $y $cw $ch
            Add-AdRect $sb $cx $y 5 $ch $sevColor[$c.Worst] 2
            Add-AdText $sb ($cx + 22) ($y + 32) $c.Name 15 '' '700' 'start' ([int](($cw - 90) / 8.4))
            Add-AdText $sb ($cx + $cw - 20) ($y + 32) "$($c.Items.Count)" 18 $(if ($c.Items.Count) { $sevText[$c.Worst] } else { $AC.Good }) '700' 'end'
            if ($c.Items.Count) {
                $segs = @($sevOrder | ForEach-Object { $n = @($c.Items | Where-Object Severity -eq $_).Count; if ($n) { @{ V = $n; C = $sevColor[$_] } } })
                Add-AdStacked $sb ($cx + 22) ($y + 46) ($cw - 42) 8 $segs
                $counts = (@($sevOrder | ForEach-Object { $n = @($c.Items | Where-Object Severity -eq $_).Count; if ($n) { "$(TX "Sev_$_") $n" } })) -join ' · '
                Add-AdText $sb ($cx + 22) ($y + 74) $counts 12 $AC.Muted
                $iy0 = $y + 92; $colW = ($cw - 44) / $itemCols
                $list = @($c.Items | Select-Object -First $maxItems); $perCol = [math]::Ceiling($list.Count / $itemCols)
                for ($k = 0; $k -lt $list.Count; $k++) {
                    $it = $list[$k]; $ix = $cx + 22 + [math]::Floor($k / $perCol) * $colW; $iy = $iy0 + ($k % $perCol) * $itemH
                    [void](Add-AdTag $sb $ix $iy (TX "Sev_$($it.Severity)").ToUpperInvariant() $sevColor["$($it.Severity)"] '#FFFFFF' $tagW)
                    Add-AdText $sb ($ix + $tagW + 10) ($iy + 13) "$($it.Title)" 12.5 '' 'normal' 'start' ([int](($colW - 20 - $tagW) / 6.6))
                }
                $iy = $iy0 + $perCol * $itemH
                if ($c.Items.Count -gt $maxItems) {
                    $more = if ($lang -eq 'sv') { "+ $($c.Items.Count - $maxItems) till i Word- och Excel-filerna" } else { "+ $($c.Items.Count - $maxItems) more in the Word and Excel files" }
                    Add-AdText $sb ($cx + 22) ($iy + 13) $more 12 $AC.Muted
                }
            }
            else {
                Add-AdText $sb ($cx + 22) ($y + 74) "✓ $(TX 'Sev_OK')" 13 $AC.Good '600'
            }
        }
        $y += $ch + $gap
    }

    # ---- legend ----
    $y += 12
    Add-AdText $sb $x0 $y (TX 'Map_Legend') 12 $AC.Muted
    $lx = $x0 + 330
    foreach ($lvl in @($sevOrder) + 'OK') {
        Add-AdRect $sb $lx ($y - 10) 12 12 $sevColor[$lvl] 3
        $lab = TX "Sev_$lvl"
        Add-AdText $sb ($lx + 18) $y $lab 12 $AC.Muted
        $lx += 18 + [math]::Round($lab.Length * 6.8) + 26
    }

    if ($notCollected.Count) {
        $y += 26
        $nc = if ($lang -eq 'sv') { 'Finns inte i exporten (samla in under Collect data): ' } else { 'Not in this export (collect it under Collect data): ' }
        $ncLines = @(Split-AdText ($nc + ($notCollected -join ', ')) 190)
        for ($q = 0; $q -lt $ncLines.Count; $q++) { if ($q) { $y += 18 }; Add-AdText $sb $x0 $y $ncLines[$q] 12 $AC.Muted }
    }

    $H = [int][math]::Ceiling($y + 64)
    $expName = Split-Path ($exportFolder -replace '\\', '/') -Leaf
    Add-AdFooter $sb $W $H "$(if ($lang -eq 'sv') { 'Källa: Autodoc-export' } else { 'Source: Autodoc export' }) $expName" "Autodoc 1.0 · $title"
    [void]$sb.AppendLine('</svg>')
    $dir = Split-Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    [System.IO.File]::WriteAllText($Path, $sb.ToString().Replace('__ADH__', "$H"), [System.Text.UTF8Encoding]::new($false))
    return $Path
}
