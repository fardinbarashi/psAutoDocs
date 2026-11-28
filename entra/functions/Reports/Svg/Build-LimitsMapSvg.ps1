# Autodoc v1.0
function Build-LimitsMapSvg {
    <#
        Service limits: each tracked Microsoft Entra limit with current use,
        the limit and its type, sorted by how close the tenant is. Limits come
        from Config\EntraServiceLimits.json (transcribed from Microsoft Learn).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $lim = @($f.Limits | Sort-Object { - [double]$_.PercentUsed })
    if (-not $lim.Count) { Write-Host "No limit data for this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }
    $inv = [System.Globalization.CultureInfo]::InvariantCulture
    $top = [double]$lim[0].PercentUsed
    $near = @($lim | Where-Object { [double]$_.PercentUsed -ge 85 }).Count

    $m = New-AdMap -Facts $f -Area 'Service limits' -Sub "$($lim.Count) limits tracked · highest $($top.ToString($inv))% · $(if ($near) { "$near at 85% or more" } else { 'none at 85% or more' })"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y

    Add-AdFilterInfo $sb ($x0 + $m.Inner) ($y - 12) 'lim' 'Click a status under the table to show only those limits'
    $cols = @(@{ H = 'Limit'; W = 420 }, @{ H = 'Usage'; W = 420 }, @{ H = 'Current / limit'; W = 250; A = 'end' }, @{ H = 'Status'; W = 214 })
    [void](Add-AdTable $sb $x0 $y $cols @() 0)
    $y += 32; $rowH = 54; $i = 0
    foreach ($l in $lim) {
        $p = [double]$l.PercentUsed
        $key = if ($p -ge 85) { 'act' } elseif ($p -ge 60) { 'plan' } else { 'ok' }
        Open-AdRow $sb 'lim' $key $y $rowH
        Add-AdStripe $sb $x0 $y $m.Inner $rowH ($i % 2 -eq 1)
        Add-AdText $sb ($x0 + 12) ($y + 23) "$($l.Label)" 14 '' '600' 'start' 50
        Add-AdText $sb ($x0 + 12) ($y + 41) "$($l.Type)" 11 $AC.Muted 'normal' 'start' 60
        $bc = if ($p -ge 85) { $AC.Bad } elseif ($p -ge 60) { $AC.Warn } else { $AC.Primary }
        Add-AdBar $sb ($x0 + 432) ($y + 21) 396 12 $p $bc
        Add-AdText $sb ($x0 + 840 + 238) ($y + 32) "$(& $n $l.Current) / $(& $n $l.Limit)" 13 '' 'normal' 'end'
        $st = if ($p -gt 100) { @('Over the limit', $AC.Bad) } elseif ($p -ge 85) { @('Act now', $AC.Bad) } elseif ($p -ge 60) { @('Plan ahead', $AC.WarnText) } else { @('OK', $AC.Good) }
        Add-AdText $sb ($x0 + 1102) ($y + 32) "$($p.ToString($inv))% · $($st[0])" 13 $st[1] '700'
        [void]$sb.AppendLine("<line x1='$x0' y1='$($y + $rowH)' x2='$($x0 + $m.Inner)' y2='$($y + $rowH)' stroke='$($AC.Line)'/>")
        Close-AdRow $sb
        $y += $rowH; $i++
    }
    $y += 26
    $lx = $x0
    foreach ($s in @(@('Under 60% – OK', $AC.Primary, 'ok'), @('60% – plan ahead', $AC.Warn, 'plan'), @('85% – act now', $AC.Bad, 'act'))) {
        Add-AdLegendFilter $sb $lx $y 'lim' $s[2] $s[0] $s[1] 170; $lx += 200
    }
    Add-AdText $sb ($x0 + $m.Inner) $y 'Limits from Microsoft Learn: Microsoft Entra service limits and restrictions' 12 $AC.Muted 'normal' 'end'

    Complete-AdMap -Map $m -Bottom $y -Source 'Autodoc export' -MapLabel 'Service limits' -FileName 'Entra ID - Service limits' -RemovePattern '*Service limits*.svg' -SourceFolder $SourceFolder
}
