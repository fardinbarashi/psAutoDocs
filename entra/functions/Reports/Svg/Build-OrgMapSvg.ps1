# Autodoc v1.0
function Build-OrgMapSvg {
    <#
        Organisation: members by department (rows) and office (columns) as a
        heat map, with totals. Departments and offices come from the user
        attributes Department and OfficeLocation; guests are left out.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [int]$MaxRows = 16,
        [int]$MaxColumns = 12
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $u = $f.Users
    if (-not $u -or -not $u.Members) { Write-Host "No user data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $depts = @($u.Departments | Select-Object -First $MaxRows)
    $offs = @($u.Offices | Select-Object -First $MaxColumns | Sort-Object Name)
    $max = 1; $min = [int]::MaxValue
    foreach ($d in $depts) { foreach ($o in $offs) { $v = [int]$u.Org["$($d.Name)`t$($o.Name)"]; $max = [math]::Max($max, $v); if ($v -gt 0) { $min = [math]::Min($min, $v) } } }
    if ($min -ge $max) { $min = 0 }
    $scale = { param($v) if ($v -le 0) { 0 } else { [math]::Max(0.01, ($v - $min) / [math]::Max(1, $max - $min)) } }

    $sub = "$(& $n $u.Members) members by department and office · $(& $n $u.Guests) guests are not included"
    $m = New-AdMap -Facts $f -Area 'Organisation' -Sub $sub
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y
    $labelW = 230; $totW = 90; $cellW = ($m.Inner - $labelW - $totW) / [math]::Max(1, $offs.Count); $cellH = 40

    # office names turned 35 degrees so long names do not run into each other
    $headH = Add-AdColumnHeads $sb ($x0 + $labelW) $y $cellW @($offs | ForEach-Object { $_.Name })
    $y += $headH - 26
    Add-AdText $sb $x0 ($y + 14) 'Department' 12 $AC.Muted '700'
    Add-AdText $sb ($x0 + $m.Inner - 8) ($y + 14) 'Total' 12 $AC.Muted '700' 'end'
    $y += 26
    foreach ($d in $depts) {
        Add-AdText $sb $x0 ($y + 26) $d.Name 13 '' '600' 'start' 30
        for ($j = 0; $j -lt $offs.Count; $j++) {
            $v = [int]$u.Org["$($d.Name)`t$($offs[$j].Name)"]
            $hc = Get-AdHeatColor (& $scale $v)
            Add-AdRect $sb ($x0 + $labelW + $j * $cellW + 2) $y ($cellW - 4) ($cellH - 4) $hc[0] 4
            Add-AdText $sb ($x0 + $labelW + $j * $cellW + $cellW / 2) ($y + 24) (& $n $v) 12 $hc[1] 'normal' 'middle'
        }
        Add-AdText $sb ($x0 + $m.Inner - 8) ($y + 24) (& $n $d.Count) 13 '' '700' 'end'
        $y += $cellH
    }
    [void]$sb.AppendLine("<line x1='$x0' y1='$($y + 4)' x2='$($x0 + $m.Inner)' y2='$($y + 4)' stroke='$($AC.Navy)'/>")
    Add-AdText $sb $x0 ($y + 28) 'Total' 13 '' '700'
    for ($j = 0; $j -lt $offs.Count; $j++) { Add-AdText $sb ($x0 + $labelW + $j * $cellW + $cellW / 2) ($y + 28) (& $n $offs[$j].Count) 13 '' '700' 'middle' }
    Add-AdText $sb ($x0 + $m.Inner - 8) ($y + 28) (& $n $u.Members) 13 '' '700' 'end'
    $y += 56

    # scale
    Add-AdText $sb $x0 ($y + 12) 'Users' 12 $AC.Muted
    for ($k = 0; $k -lt 5; $k++) { $hc = Get-AdHeatColor ($k / 4.0 * 0.99); Add-AdRect $sb ($x0 + 50 + $k * 34) $y 30 16 $hc[0] 3 }
    Add-AdText $sb ($x0 + 230) ($y + 12) "$(& $n $min) → $(& $n $max) users per cell" 12 $AC.Muted
    $more = @()
    if ($u.Departments.Count -gt $depts.Count) { $more += "$($u.Departments.Count - $depts.Count) smaller departments" }
    if ($u.Offices.Count -gt $offs.Count) { $more += "$($u.Offices.Count - $offs.Count) smaller offices" }
    if ($more) { Add-AdText $sb ($x0 + $m.Inner) ($y + 12) ("Not shown: " + ($more -join ' and ') + ' – see Excel sheets 03 and 04') 12 $AC.Muted 'normal' 'end' }
    $y += 20

    Complete-AdMap -Map $m -Bottom $y -Source 'UserInformation' -MapLabel 'Organisation' -FileName 'Entra ID - Organization Department Officelocation chart' -RemovePattern '*Organization*.svg' -SourceFolder $SourceFolder
}
