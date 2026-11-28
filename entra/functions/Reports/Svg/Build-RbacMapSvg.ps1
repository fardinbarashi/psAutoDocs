# Autodoc v1.0
function Build-RbacMapSvg {
    <#
        Directory roles by category. Each role shows a PRIV or READ tag, one
        dot per assignment (filled = active, ring = eligible through PIM) and
        the count. Below: every assignment with the holder's name.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $r = $f.Rbac
    if (-not $r) { Write-Host "No RBAC data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC

    $m = New-AdMap -Facts $f -Area 'Directory roles' -Sub "$($r.Roles.Count) roles in use · $($r.Total) assignments · $($r.Active) active · $($r.Eligible) eligible through PIM"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16

    # legend
    $lx = $x0
    [void]$sb.AppendLine("<circle cx='$($lx + 6)' cy='$($y + 2)' r='6' fill='$($AC.Primary)'/>"); Add-AdText $sb ($lx + 18) ($y + 7) 'Active' 13 $AC.Muted; $lx += 90
    [void]$sb.AppendLine("<circle cx='$($lx + 6)' cy='$($y + 2)' r='5' fill='none' stroke='$($AC.Primary)' stroke-width='2'/>"); Add-AdText $sb ($lx + 18) ($y + 7) 'Eligible (PIM)' 13 $AC.Muted; $lx += 140
    [void](Add-AdTag $sb $lx ($y - 7) 'PRIV' $AC.Bad '#FFFFFF'); Add-AdText $sb ($lx + 46) ($y + 7) 'Privileged role' 13 $AC.Muted; $lx += 170
    [void](Add-AdTag $sb $lx ($y - 7) 'READ' '#E9EDF2' $AC.Text); Add-AdText $sb ($lx + 46) ($y + 7) 'Read-only role' 13 $AC.Muted
    $y += 30

    $cats = @($r.Roles | Group-Object Category | Sort-Object @{ e = { - (($_.Group | ForEach-Object { $_.Active + $_.Eligible }) | Measure-Object -Sum).Sum } })
    $cw = ($m.Inner - $gap) / 2
    $colY = @($y, $y)
    foreach ($cg in $cats) {
        $col = if ($colY[0] -le $colY[1]) { 0 } else { 1 }
        $cx = $x0 + $col * ($cw + $gap); $cy = $colY[$col]
        $roles = @($cg.Group)
        $h = 62 + $roles.Count * 34
        $tot = ($roles | ForEach-Object { $_.Active + $_.Eligible } | Measure-Object -Sum).Sum
        Add-AdCard $sb $cx $cy $cw $h
        Add-AdText $sb ($cx + 20) ($cy + 32) $cg.Name 15 '' '700'
        Add-AdText $sb ($cx + $cw - 20) ($cy + 32) "$($roles.Count) $(if ($roles.Count -eq 1) { 'role' } else { 'roles' }) · $tot" 12 $AC.Muted 'normal' 'end'
        $ry = $cy + 50
        foreach ($ro in $roles) {
            $tx = $cx + 20
            if ($ro.Privileged) { [void](Add-AdTag $sb $tx ($ry + 6) 'PRIV' $AC.Bad '#FFFFFF' 40) } elseif ($ro.ReadOnly) { [void](Add-AdTag $sb $tx ($ry + 6) 'READ' '#E9EDF2' $AC.Text 40) }
            Add-AdText $sb ($tx + 50) ($ry + 20) $ro.Role 13 '' '600' 'start' 40
            $dx = $cx + $cw * 0.58
            $dots = $ro.Active + $ro.Eligible; $step = [math]::Min(16, ($cw * 0.42 - 70) / [math]::Max(1, $dots))
            for ($k = 0; $k -lt $dots; $k++) {
                $px = [math]::Round($dx + $k * $step, 1)
                if ($k -lt $ro.Active) { [void]$sb.AppendLine("<circle cx='$px' cy='$($ry + 15)' r='6' fill='$($AC.Primary)'/>") }
                else { [void]$sb.AppendLine("<circle cx='$px' cy='$($ry + 15)' r='5' fill='#FFFFFF' stroke='$($AC.Primary)' stroke-width='2'/>") }
            }
            Add-AdText $sb ($cx + $cw - 20) ($ry + 20) "$dots" 13 '' '700' 'end'
            $ry += 34
        }
        $colY[$col] = $cy + $h + $gap
    }
    $y = [math]::Max($colY[0], $colY[1]) + 14

    # every assignment
    Add-AdText $sb $x0 ($y + 4) 'All role assignments' 15 '' '700'
    $y += 18
    $typeTag = @{ User = @('USER', $AC.BlueSoft, $AC.PrimaryDark); Group = @('GROUP', $AC.BadSoft, '#7A1B21'); ServicePrincipal = @('APP', $AC.WarnSoft, '#7A4A0E') }
    $cols = @(@{ H = 'Role'; W = 420 }, @{ H = 'Holder'; W = 520 }, @{ H = 'Type'; W = 140; A = 'middle' }, @{ H = 'Assignment'; W = 224 })
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($ro in $r.Roles) {
        foreach ($h in @($ro.Holders | Sort-Object Eligible, Principal)) {
            $tt = $typeTag["$($h.Type)"]; if (-not $tt) { $tt = @("$($h.Type)".ToUpperInvariant(), '#E9EDF2', $AC.Text) }
            $rows.Add(@(@{ T = $ro.Role; B = $true }, $h.Principal, @{ T = $tt[0]; Tag = $tt[1]; C = $tt[2] }, $(if ($h.Eligible) { @{ T = 'Eligible (PIM)'; C = $AC.Good; B = $true } } else { 'Active' })))
        }
    }
    $y = Add-AdTable $sb $x0 $y $cols $rows 30 12

    Complete-AdMap -Map $m -Bottom $y -Source 'RBAC' -MapLabel 'Directory roles' -FileName 'Entra ID - RBAC roles by category' -RemovePattern '*RBAC roles*.svg' -SourceFolder $SourceFolder
}
