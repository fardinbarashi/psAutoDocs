# Autodoc v1.0
function Build-GroupDeptMapSvg {
    <#
        Groups x departments: the largest groups (rows) and how many of their
        members come from each department (columns), as a heat map. Replaces
        the per-letter matrices and the per-group list, which grew to one very
        large file per starting letter.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [int]$Top = 10
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $gd = Get-AdGroupDeptFacts -SourceFolder $SourceFolder -Top $Top
    if (-not $gd -or -not $gd.Groups.Count) { Write-Host "No group membership data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'Groups × departments' -Sub "$(& $n $gd.GroupCount) groups with members · $(& $n $gd.Memberships) memberships · the $($gd.Groups.Count) largest groups shown"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y
    $labelW = 250; $totW = 90; $dc = $gd.Departments.Count
    $cellW = ($m.Inner - $labelW - $totW) / [math]::Max(1, $dc); $cellH = 50
    $max = 1; foreach ($g in $gd.Groups) { foreach ($v in $g.Cells) { $max = [math]::Max($max, $v) } }

    # department names turned 35 degrees so long names do not run into each other
    $headH = Add-AdColumnHeads $sb ($x0 + $labelW) $y $cellW @($gd.Departments) 11
    $y += $headH - 26
    Add-AdText $sb $x0 ($y + 14) 'Group' 12 $AC.Muted '700'
    Add-AdText $sb ($x0 + $m.Inner - 8) ($y + 14) 'Members' 12 $AC.Muted '700' 'end'
    $y += 26
    foreach ($g in $gd.Groups) {
        Add-AdText $sb $x0 ($y + 29) $g.Name 13 '' '600' 'start' 32
        for ($j = 0; $j -lt $dc; $j++) {
            $v = [int]$g.Cells[$j]; $hc = Get-AdHeatColor ($v / $max)
            Add-AdRect $sb ($x0 + $labelW + $j * $cellW + 2) $y ($cellW - 4) ($cellH - 4) $hc[0] 4
            Add-AdText $sb ($x0 + $labelW + $j * $cellW + $cellW / 2) ($y + 28) (& $n $v) 13 $hc[1] '600' 'middle'
        }
        Add-AdText $sb ($x0 + $m.Inner - 8) ($y + 29) (& $n $g.Total) 13 '' '700' 'end'
        $y += $cellH
    }
    $y += 20
    Add-AdText $sb $x0 ($y + 12) 'Members from the department' 12 $AC.Muted
    for ($k = 0; $k -lt 5; $k++) { $hc = Get-AdHeatColor ($k / 4.0 * 0.99); Add-AdRect $sb ($x0 + 190 + $k * 34) $y 30 16 $hc[0] 3 }
    Add-AdText $sb ($x0 + 370) ($y + 12) 'few → many' 12 $AC.Muted
    if ($gd.DeptCount -gt $dc) { Add-AdText $sb ($x0 + $m.Inner) ($y + 12) "$($gd.DeptCount - $dc) smaller departments not shown" 12 $AC.Muted 'normal' 'end' }
    $y += 20

    Complete-AdMap -Map $m -Bottom $y -Source 'GroupMembers' -MapLabel 'Groups × departments' -FileName 'Entra ID - Groups x departments' -RemovePattern '*Groups x departments*.svg' -SourceFolder $SourceFolder
}
