# Autodoc v1.0
function Build-GroupsMapSvg {
    <#
        Groups: totals and housekeeping figures, type, source, members per
        group, visibility of Microsoft 365 groups and other properties. The
        full list of groups is in the Excel workbook.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $g = $f.Groups
    if (-not $g) { Write-Host "No group data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'Groups' -Sub "$(& $n $g.Total) groups · summary and housekeeping – the full list is in the Excel workbook"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    $w4 = ($m.Inner - 3 * $gap) / 4
    Add-AdKpi $sb $x0 $y $w4 120 'Groups' (& $n $g.Total) "$(Format-AdPct $g.OnPrem $g.Total) synced from on-premises AD"
    Add-AdKpi $sb ($x0 + ($w4 + $gap)) $y $w4 120 'Without owner' (& $n $g.NoOwner) "$(Format-AdPct $g.NoOwner $g.Total) of all groups" $(if ($g.NoOwner) { $AC.Bad } else { '' })
    Add-AdKpi $sb ($x0 + 2 * ($w4 + $gap)) $y $w4 120 'Empty (0 members)' (& $n $g.Empty) "$(Format-AdPct $g.Empty $g.Total) of all groups" $(if ($g.Empty) { $AC.Bad } else { '' })
    Add-AdKpi $sb ($x0 + 3 * ($w4 + $gap)) $y $w4 120 'Role-assignable' (& $n $g.RoleAssignable) 'limit 500 per tenant'
    $y += 120 + 24

    $w3 = ($m.Inner - 2 * $gap) / 3; $ph = 300
    # by type
    Add-AdCard $sb $x0 $y $w3 $ph
    Add-AdPanelTitle $sb ($x0 + 24) ($y + 36) 'By type'
    $ry = $y + 58
    foreach ($t in @(@('Security', $g.Security), @('Microsoft 365', $g.M365), @('Dynamic', $g.Dynamic), @('Other', $g.Other))) {
        Add-AdBarRow $sb ($x0 + 24) $ry ($w3 - 48) $t[0] (& $n $t[1]) (100 * $t[1] / [math]::Max(1, $g.Total)); $ry += 44
    }
    Add-AdText $sb ($x0 + 24) ($y + $ph - 46) 'Source' 13 $AC.Muted '600'
    Add-AdStacked $sb ($x0 + 24) ($y + $ph - 36) ($w3 - 48) 10 @(@{ V = $g.Cloud; C = $AC.Primary }, @{ V = $g.OnPrem; C = '#8C6D3F' })
    Add-AdText $sb ($x0 + 24) ($y + $ph - 10) "Cloud · $(& $n $g.Cloud)    Synced from AD · $(& $n $g.OnPrem)" 12 $AC.Muted

    # members per group (columns)
    $xm = $x0 + $w3 + $gap
    Add-AdCard $sb $xm $y $w3 $ph
    Add-AdPanelTitle $sb ($xm + 24) ($y + 36) 'Members per group' 'number of groups' ($w3 - 48)
    $keys = @($g.Sizes.Keys); $max = 1; foreach ($k in $keys) { $max = [math]::Max($max, [int]$g.Sizes[$k]) }
    $bw = ($w3 - 48) / $keys.Count; $base = $y + $ph - 40; $hmax = 170
    for ($i = 0; $i -lt $keys.Count; $i++) {
        $v = [int]$g.Sizes[$keys[$i]]; $h = [math]::Max(3, $hmax * $v / $max)
        $bx = $xm + 24 + $i * $bw + 4
        Add-AdRect $sb $bx ($base - $h) ($bw - 8) $h $(if ($keys[$i] -eq '0') { $AC.Bad } else { $AC.Primary }) 3
        Add-AdText $sb ($bx + ($bw - 8) / 2) ($base - $h - 6) (& $n $v) 11 '' '600' 'middle'
        Add-AdText $sb ($bx + ($bw - 8) / 2) ($base + 18) $keys[$i] 11 $AC.Muted 'normal' 'middle'
    }

    # visibility + other
    $xv = $x0 + 2 * ($w3 + $gap)
    Add-AdCard $sb $xv $y $w3 $ph
    Add-AdPanelTitle $sb ($xv + 24) ($y + 36) 'Visibility (Microsoft 365 groups)'
    $ry = $y + 66
    foreach ($kv in @($g.Visibility.GetEnumerator() | Sort-Object { - $_.Value })) { Add-AdLegendRow $sb ($xv + 24) $ry ($w3 - 48) $AC.Light $kv.Key (& $n $kv.Value); $ry += 26 }
    $ry += 16
    Add-AdText $sb ($xv + 24) $ry 'Other' 13 $AC.Muted '600'; $ry += 14
    foreach ($o in @(@('Mail-enabled', $g.MailEnabled), @('Role-assignable', $g.RoleAssignable), @('Dynamic membership', $g.Dynamic))) { Add-AdLegendRow $sb ($xv + 24) $ry ($w3 - 48) $AC.Neutral $o[0] (& $n $o[1]); $ry += 26 }
    $y += $ph

    Complete-AdMap -Map $m -Bottom $y -Source 'EntraGroups, EntraGroupsBasicInfo' -MapLabel 'Groups' -FileName 'Entra ID - Groups (all)' -RemovePattern '*Groups (all)*.svg' -SourceFolder $SourceFolder
}
