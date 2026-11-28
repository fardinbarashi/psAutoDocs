# Autodoc v1.0
function Build-ConditionalAccessMapSvg {
    <#
        Conditional Access: which common protections exist (and in which
        state), one row per policy, and below that one card per policy with
        who and what it includes and excludes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $ca = $f.CA
    if (-not $ca) { Write-Host "No Conditional Access data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC

    $m = New-AdMap -Facts $f -Area 'Conditional Access' -Sub "$($ca.Total) policies · $($ca.Enabled) enabled · $($ca.ReportOnly) report-only · $($ca.Disabled) disabled"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y

    # coverage chips
    Add-AdText $sb $x0 ($y + 4) 'Protections found in the policies' 15 '' '700'
    $y += 18; $cx = $x0
    foreach ($cv in $ca.Coverage) {
        $txt = switch ($cv.State) { 'Enabled' { "✓ $($cv.Label)" } 'Report-only' { "! $($cv.Label) – report-only" } default { "– $($cv.Label) – not found" } }
        $fill = switch ($cv.State) { 'Enabled' { $AC.GoodSoft } 'Report-only' { $AC.WarnSoft } default { '#EEF0F3' } }
        $col = switch ($cv.State) { 'Enabled' { '#14532D' } 'Report-only' { '#7A4A0E' } default { $AC.Muted } }
        $w = [math]::Round($txt.Length * 13 * 0.56 + 28)
        if ($cx + $w -gt $x0 + $m.Inner) { $cx = $x0; $y += 42 }
        [void](Add-AdChip $sb $cx $y $txt $fill $col)
        $cx += $w + 10
    }
    $y += 31 + 28

    # policy table
    $stateCell = { param($s) switch ($s) { 'Enabled' { @{ T = 'Enabled'; C = $AC.Good; B = $true } } 'Report-only' { @{ T = 'Report-only'; C = $AC.WarnText; B = $true } } default { @{ T = 'Disabled'; C = $AC.Muted; B = $true } } } }
    $cols = @(@{ H = 'Policy'; W = 330 }, @{ H = 'Users'; W = 190 }, @{ H = 'Cloud apps'; W = 210 }, @{ H = 'Conditions'; W = 230 }, @{ H = 'Grant / session'; W = 224 }, @{ H = 'State'; W = 120 })
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($p in $ca.Policies) { $rows.Add(@(@{ T = $p.Name; B = $true }, $p.Users, $p.Apps, $p.Conditions, $p.Grant, (& $stateCell $p.State))) }
    $y = Add-AdTable $sb $x0 $y $cols $rows 38
    $y += 30

    # per-policy cards
    $none = { param($v) $t = "$v".Trim(); (-not $t) -or $t -eq 'None' }
    $val = { param($a, $b) if (-not (& $none $b)) { "$b" } elseif (-not (& $none $a)) { "$a" } else { '' } }
    Add-AdText $sb $x0 ($y + 4) 'Per-policy detail' 15 '' '700'
    $y += 22
    $cw = ($m.Inner - 16) / 2; $i = 0; $rowTop = $y; $rowMax = 0
    foreach ($p in $ca.Policies) {
        $r = $p.Raw
        $lines = @()
        foreach ($pair in @(
                @('Include users', (& $val $r.IncludeUsersRaw $r.IncludeUsersResolved)), @('Exclude users', (& $val $r.ExcludeUsersRaw $r.ExcludeUsersResolved)),
                @('Include groups', (& $val $r.IncludeGroupsRaw $r.IncludeGroupsResolved)), @('Exclude groups', (& $val $r.ExcludeGroupsRaw $r.ExcludeGroupsResolved)),
                @('Include roles', (& $val $r.IncludeRolesRaw $r.IncludeRolesResolved)), @('Exclude roles', (& $val $r.ExcludeRolesRaw $r.ExcludeRolesResolved)),
                @('Apps', $p.Apps), @('Exclude apps', (& $val $r.ExcludeApplicationsRaw $r.ExcludeApplicationsResolved)),
                @('Locations', (& $val $r.IncludeLocationsRaw $r.IncludeLocationsResolved)), @('Exclude locations', (& $val $r.ExcludeLocationsRaw $r.ExcludeLocationsResolved)),
                @('Client apps', "$($r.ClientAppTypes)"), @('Conditions', $p.Conditions), @('Grant / session', $p.Grant))) {
            if ("$($pair[1])" -and "$($pair[1])" -ne '—' -and "$($pair[1])" -ne 'None') { $lines += , $pair }
        }
        $h = 58 + $lines.Count * 22
        $cx = $x0 + ($i % 2) * ($cw + 16)
        if ($i % 2 -eq 0) { $rowTop = $y; $rowMax = 0 }
        Add-AdCard $sb $cx $rowTop $cw $h
        $sc = & $stateCell $p.State
        Add-AdText $sb ($cx + 20) ($rowTop + 30) $p.Name 14 '' '700' 'start' 62
        Add-AdText $sb ($cx + $cw - 20) ($rowTop + 30) $sc.T 12 $sc.C '700' 'end'
        $ly = $rowTop + 56
        foreach ($ln in $lines) {
            Add-AdText $sb ($cx + 20) $ly $ln[0] 12 $AC.Muted '600'
            Add-AdText $sb ($cx + 150) $ly $ln[1] 12 '' 'normal' 'start' 70
            $ly += 22
        }
        $rowMax = [math]::Max($rowMax, $h)
        if ($i % 2 -eq 1 -or $i -eq $ca.Policies.Count - 1) { $y = $rowTop + $rowMax + 16 }
        $i++
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'ConditionalAccess' -MapLabel 'Conditional Access' -FileName 'Entra ID - Conditional Access policies' -RemovePattern '*Conditional Access*.svg' -SourceFolder $SourceFolder
}
