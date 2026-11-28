# Autodoc v1.0
function Build-LicenceMapSvg {
    <#
        Licences: purchased products sorted by utilisation, with the friendly
        product name (SKU code underneath), a usage bar, used / total, free
        units and a status. Free and trial products are listed at the bottom.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $l = $f.Licences
    if (-not $l) { Write-Host "No licence data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'Licences' -Sub "$($l.Products.Count) purchased products · $($l.FreeTrial.Count) free or trial products"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16

    # status from the share of free units: <= 10 % critical, <= 30 % watch
    $status = {
        param($p)
        if ($p.Enabled -le 0) { return @('No units', $AC.Neutral, 'none') }
        $freePct = 100 * $p.Free / $p.Enabled
        if ($freePct -le 10) { return @('Critical', $AC.Bad, 'crit') }
        if ($freePct -le 30) { return @('Watch', $AC.WarnText, 'watch') }
        @('OK', $AC.Good, 'ok')
    }
    $crit = @($l.Products | Where-Object { $_.Enabled -gt 0 -and (100 * $_.Free / $_.Enabled) -le 10 })

    $w3 = ($m.Inner - 2 * $gap) / 3
    $pUsed = if ($l.Units) { 100 * $l.Used / $l.Units } else { 0 }
    # the cards and the legend filter the product table (in a browser)
    Open-AdFilter $sb 'lic' '*' 'Click to show every product'
    Add-AdKpi $sb $x0 $y $w3 130 'Units in use' (Format-AdPct $l.Used $l.Units) "$(& $n $l.Used) of $(& $n $l.Units) units" '' $pUsed (Get-AdStatusColor $pUsed)
    Close-AdFilter $sb
    Open-AdFilter $sb 'lic' 'unused' 'Click to show only products with unused units - click again to show all'
    Add-AdKpi $sb ($x0 + $w3 + $gap) $y $w3 130 'Unused units' (& $n ($l.Units - $l.Used)) 'purchased but not assigned'
    Close-AdFilter $sb
    Open-AdFilter $sb 'lic' 'crit' 'Click to show only the products close to the limit - click again to show all'
    Add-AdKpi $sb ($x0 + 2 * ($w3 + $gap)) $y $w3 130 'Close to the limit' "$($crit.Count)" '10% or fewer units free' $(if ($crit.Count) { $AC.Bad } else { '' })
    Close-AdFilter $sb
    $y += 130 + 28

    # legend
    $lx = $x0
    foreach ($s in @(@('Critical · 10% or fewer free', $AC.Bad, 'crit'), @('Watch · 11–30% free', $AC.Warn, 'watch'), @('OK · more than 30% free', $AC.Good, 'ok'))) {
        Add-AdLegendFilter $sb $lx $y 'lic' $s[2] $s[0] $s[1] 230
        $lx += 260
    }
    Add-AdFilterInfo $sb ($x0 + $m.Inner) $y 'lic' 'Click a box or a status to show only those products'
    $y += 20

    # table
    $cols = @(@{ H = 'Product'; W = 460 }, @{ H = 'Utilisation'; W = 380 }, @{ H = 'Used / total'; W = 180; A = 'end' }, @{ H = 'Free'; W = 120; A = 'end' }, @{ H = 'Status'; W = 164 })
    $tw = 0; foreach ($c in $cols) { $tw += $c.W }
    [void](Add-AdTable $sb $x0 $y $cols @() 0)
    $y += 32
    $rowH = 52; $i = 0
    foreach ($p in $l.Products) {
        $st = & $status $p
        Open-AdRow $sb 'lic' "$($st[2])$(if ($p.Free -gt 0) { ' unused' })" $y $rowH
        Add-AdStripe $sb $x0 $y $tw $rowH ($i % 2 -eq 1)
        Add-AdText $sb ($x0 + 12) ($y + 22) $p.Name 14 '' '600' 'start' 52
        Add-AdText $sb ($x0 + 12) ($y + 40) $p.Sku 11 $AC.Muted 'normal' 'start' 60
        $bx = $x0 + 460 + 12
        Add-AdBar $sb $bx ($y + 21) 290 10 $p.Util (Get-AdStatusColor $p.Util)
        Add-AdText $sb ($bx + 356) ($y + 31) "$($p.Util)%" 13 '' '600' 'end'
        Add-AdText $sb ($x0 + 460 + 380 + 180 - 12) ($y + 31) "$(& $n $p.Consumed) / $(& $n $p.Enabled)" 13 '' 'normal' 'end'
        Add-AdText $sb ($x0 + 460 + 380 + 180 + 120 - 12) ($y + 31) (& $n $p.Free) 13 '' '600' 'end'
        Add-AdRect $sb ($x0 + 1140 + 12) ($y + 21) 10 10 $st[1] 2
        Add-AdText $sb ($x0 + 1140 + 30) ($y + 31) $st[0] 13 $st[1] '600'
        [void]$sb.AppendLine("<line x1='$x0' y1='$($y + $rowH)' x2='$($x0 + $tw)' y2='$($y + $rowH)' stroke='$($AC.Line)'/>")
        Close-AdRow $sb
        $y += $rowH; $i++
    }

    if ($l.FreeTrial.Count) {
        $y += 30
        Add-AdText $sb $x0 $y 'Free and trial products' 15 '' '700'
        $y += 14; $cx = $x0
        foreach ($p in $l.FreeTrial) {
            $label = "$($p.Name) · $(& $n $p.Consumed) users"
            $w = [math]::Round($label.Length * 13 * 0.56 + 28)
            if ($cx + $w -gt $x0 + $m.Inner) { $cx = $x0; $y += 40 }
            [void](Add-AdChip $sb $cx $y $label $AC.BlueSoft $AC.PrimaryDark)
            $cx += $w + 10
        }
        $y += 31
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'LicensesInformation, sorted by utilisation' -MapLabel 'Licences' -FileName 'Entra ID - Licenses (SKUs)' -RemovePattern '*Licenses*.svg' -SourceFolder $SourceFolder
}
