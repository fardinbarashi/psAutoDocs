# Autodoc v1.0
function Build-GroupOwnerMapSvg {
    <#
        Group owners: how many people own groups, the largest owners, owner
        coverage, and a table of every owner with the groups they own.
        Groups without an owner are listed in the Excel workbook.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $g = $f.Groups
    if (-not $g) { Write-Host "No group data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }
    $owners = @($g.Owners)

    $m = New-AdMap -Facts $f -Area 'Group owners' -Sub 'Who owns the groups, and how many groups have no owner'
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    $w4 = ($m.Inner - 3 * $gap) / 4
    $avg = if ($owners.Count) { [math]::Round((($owners | Measure-Object Count -Sum).Sum) / $owners.Count) } else { 0 }
    Add-AdKpi $sb $x0 $y $w4 120 'Owners' (& $n $owners.Count) 'people who own at least one group'
    Add-AdKpi $sb ($x0 + ($w4 + $gap)) $y $w4 120 'Groups with an owner' (& $n $g.Owned) "$avg groups per owner on average"
    Add-AdKpi $sb ($x0 + 2 * ($w4 + $gap)) $y $w4 120 'Groups without owner' (& $n $g.NoOwner) "$(Format-AdPct $g.NoOwner $g.Total) of all groups" $(if ($g.NoOwner) { $AC.Bad } else { '' })
    if ($owners.Count) { Add-AdKpi $sb ($x0 + 3 * ($w4 + $gap)) $y $w4 120 'Largest owner' "$($owners[0].Count) groups" ($owners[0].Name -replace '@.*$', '') }
    $y += 120 + 24

    $wl = $m.Inner * 0.62; $wr = $m.Inner - $wl - $gap
    $top = @($owners | Select-Object -First 8)
    $ph = 90 + [math]::Max(1, $top.Count) * 40
    Add-AdCard $sb $x0 $y $wl $ph
    Add-AdPanelTitle $sb ($x0 + 24) ($y + 36) "Top $($top.Count) owners" 'groups owned' ($wl - 48)
    $ry = $y + 56; $mx = if ($top.Count) { $top[0].Count } else { 1 }
    foreach ($o in $top) { Add-AdBarRow $sb ($x0 + 24) $ry ($wl - 48) $o.Name (& $n $o.Count) (100 * $o.Count / $mx); $ry += 40 }
    $sumTop = ($top | Measure-Object Count -Sum).Sum; $sumAll = ($owners | Measure-Object Count -Sum).Sum
    if ($sumAll) { Add-AdText $sb ($x0 + 24) ($y + $ph - 20) "The $($top.Count) largest owners hold $(& $n $sumTop) ownerships – $(Format-AdPct $sumTop $sumAll) of all." 13 $AC.Muted }

    $xr = $x0 + $wl + $gap
    Add-AdCard $sb $xr $y $wr $ph
    Add-AdPanelTitle $sb ($xr + 24) ($y + 36) 'Owner coverage'
    Add-AdStacked $sb ($xr + 24) ($y + 58) ($wr - 48) 18 @(@{ V = $g.Owned; C = $AC.Primary }, @{ V = $g.NoOwner; C = $AC.Bad })
    Add-AdLegendRow $sb ($xr + 24) ($y + 100) ($wr - 48) $AC.Primary 'With owner' "$(& $n $g.Owned) · $(Format-AdPct $g.Owned $g.Total)"
    Add-AdLegendRow $sb ($xr + 24) ($y + 128) ($wr - 48) $AC.Bad 'Without owner' "$(& $n $g.NoOwner) · $(Format-AdPct $g.NoOwner $g.Total)"
    $ny = $y + 172
    foreach ($ln in (Split-AdText 'Groups without owner are listed in the Excel workbook, sheet 05 Groups, filtered on the Owner column.' ([int](($wr - 48) / 7)))) { Add-AdText $sb ($xr + 24) $ny $ln 13 $AC.Muted; $ny += 19 }
    $y += $ph + 30

    # every owner with the groups they own
    if ($owners.Count) {
        $groupsBy = @{}
        foreach ($gr in (Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'EntraGroups')) {
            foreach ($o in @("$($gr.Owners)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'None' })) {
                if (-not $groupsBy.ContainsKey($o)) { $groupsBy[$o] = [System.Collections.Generic.List[string]]::new() }
                $groupsBy[$o].Add("$($gr.DisplayName)")
            }
        }
        Add-AdText $sb $x0 ($y + 4) 'All owners' 15 '' '700'
        $y += 18
        $cols = @(@{ H = 'Owner'; W = 360 }, @{ H = 'Groups'; W = 100; A = 'end' }, @{ H = 'Groups owned (first five)'; W = 844 })
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($o in $owners) {
            $list = if ($groupsBy.ContainsKey($o.Name)) { @($groupsBy[$o.Name] | Sort-Object) } else { @() }
            $more = if ($list.Count -gt 5) { " and $($list.Count - 5) more" } else { '' }
            $rows.Add(@(@{ T = $o.Name; B = $true }, (& $n $o.Count), ((($list | Select-Object -First 5) -join ', ') + $more)))
        }
        $y = Add-AdTable $sb $x0 $y $cols $rows 30 12
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'EntraGroups' -MapLabel 'Group owners' -FileName 'Entra ID - Group owners' -RemovePattern '*Group owners*.svg' -SourceFolder $SourceFolder
}
