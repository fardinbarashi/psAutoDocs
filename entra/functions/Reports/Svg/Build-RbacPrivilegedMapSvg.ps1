# Autodoc v1.0
function Build-RbacPrivilegedMapSvg {
    <#
        Privileged access: the privileged directory roles in use and who holds
        them (user, group or app), active or eligible. Replaces the roles x
        people matrix. Three fact boxes summarise group holders, app holders
        and how many assignments go through PIM.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $r = $f.Rbac
    if (-not $r) { Write-Host "No RBAC data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC
    $priv = @($r.Privileged)
    $privRoles = @($r.Roles | Where-Object Privileged)
    $pEl = @($priv | Where-Object Eligible).Count

    $m = New-AdMap -Facts $f -Area 'Privileged access' -Sub "$($priv.Count) privileged assignments in $($privRoles.Count) roles · $($priv.Count - $pEl) active · $pEl eligible"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    if (-not $priv.Count) {
        Add-AdText $sb $x0 ($y + 20) 'No privileged role assignments in this export.' 14 $AC.Muted
        return (Complete-AdMap -Map $m -Bottom ($y + 40) -Source 'RBAC' -MapLabel 'Privileged access' -FileName 'Entra ID - Privileged access' -RemovePattern '*Privileged access*.svg' -SourceFolder $SourceFolder)
    }

    # fact boxes
    $w3 = ($m.Inner - 2 * $gap) / 3
    $gs = @($r.PrivGroups); $as = @($r.PrivApps)
    $gText = if ($gs.Count) { (($gs | Select-Object -First 3 | ForEach-Object { "$($_.Principal) ($($_.Role))" }) -join ', ') + ' – every member of the group holds the role.' } else { 'No group holds a privileged role.' }
    $aText = if ($as.Count) { (($as | Select-Object -First 3 | ForEach-Object { "$($_.Principal) ($($_.Role))" }) -join ', ') + '.' } else { 'No app holds a privileged role.' }
    $h1 = Add-AdNote $sb $x0 $y $w3 "$($gs.Count) group $(if ($gs.Count -eq 1) { 'assignment' } else { 'assignments' })" $gText $(if ($gs.Count) { $AC.Bad } else { $AC.Good })
    $h2 = Add-AdNote $sb ($x0 + $w3 + $gap) $y $w3 "$($as.Count) app $(if ($as.Count -eq 1) { 'assignment' } else { 'assignments' })" $aText $(if ($as.Count) { $AC.Warn } else { $AC.Good })
    $h3 = Add-AdNote $sb ($x0 + 2 * ($w3 + $gap)) $y $w3 "$pEl of $($priv.Count) through PIM" "$($priv.Count - $pEl) privileged assignments are permanently active." $(if ($pEl -lt $priv.Count) { $AC.Warn } else { $AC.Good })
    $y += [math]::Max($h1, [math]::Max($h2, $h3)) + 28

    # one card per privileged role
    $typeTag = @{ User = @('USER', $AC.BlueSoft, $AC.PrimaryDark); Group = @('GROUP', $AC.BadSoft, '#7A1B21'); ServicePrincipal = @('APP', $AC.WarnSoft, '#7A4A0E') }
    $cw = ($m.Inner - 2 * $gap) / 3; $colY = @($y, $y, $y)
    foreach ($ro in $privRoles) {
        $col = 0; for ($k = 1; $k -lt 3; $k++) { if ($colY[$k] -lt $colY[$col]) { $col = $k } }
        $cx = $x0 + $col * ($cw + $gap); $cy = $colY[$col]
        $hs = @($ro.Holders | Sort-Object Eligible, Principal)
        $h = 58 + $hs.Count * 26
        Add-AdCard $sb $cx $cy $cw $h
        Add-AdRect $sb $cx $cy $cw 4 $AC.Bad 2
        Add-AdText $sb ($cx + 18) ($cy + 32) $ro.Role 14 '' '700' 'start' 36
        Add-AdText $sb ($cx + $cw - 18) ($cy + 32) "$($hs.Count)" 14 '' '700' 'end'
        $hy = $cy + 48
        foreach ($hd in $hs) {
            $tt = $typeTag["$($hd.Type)"]; if (-not $tt) { $tt = @('OTHER', '#E9EDF2', $AC.Text) }
            [void](Add-AdTag $sb ($cx + 18) $hy $tt[0] $tt[1] $tt[2] 46)
            Add-AdText $sb ($cx + 74) ($hy + 13) $hd.Principal 12 '' 'normal' 'start' 30
            Add-AdText $sb ($cx + $cw - 18) ($hy + 13) $(if ($hd.Eligible) { 'Eligible' } else { 'Active' }) 11 $(if ($hd.Eligible) { $AC.Good } else { $AC.Muted }) $(if ($hd.Eligible) { '600' } else { 'normal' }) 'end'
            $hy += 26
        }
        $colY[$col] = $cy + $h + $gap
    }
    $y = ($colY | Measure-Object -Maximum).Maximum

    Complete-AdMap -Map $m -Bottom $y -Source 'RBAC' -MapLabel 'Privileged access' -FileName 'Entra ID - Privileged access' -RemovePattern '*Privileged access*.svg' -SourceFolder $SourceFolder
}
