# Autodoc v1.0
function Build-OverviewMapSvg {
    <#
        -Style hub   : the tenant in the middle and one card per area around it,
                       each with its Azure icon, headline number and one fact.
        -Style tree  : an index of every area with its largest items, pointing
                       to the map that holds the detail (replaces the old fully
                       expanded tree, which grew to tens of thousands of items).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [ValidateSet('hub', 'tree')][string]$Style = 'hub'
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }
    $u = $f.Users; $l = $f.Licences; $g = $f.Groups; $ca = $f.CA; $r = $f.Rbac; $a = $f.Apps; $e = $f.EntApps; $d = $f.Domains

    if ($Style -eq 'hub') {
        $iconSet = $null; $iconMap = $null
        try {
            $iconSet = Get-MapIconSet -Folder (Get-MapIconFolder -BuilderRoot $PSScriptRoot)
            $iconMap = Get-IconMap
        } catch { }
        $ic = { param($k) if ($iconSet) { try { Get-MapIcon -IconSet $iconSet -Sku $k -IconMap $iconMap -PreferSvg } catch { $null } } else { $null } }

        $areas = @()
        if ($u) { $areas += @{ T = 'Users'; V = (& $n $u.Total); S = "$(& $n $u.Members) members · $(& $n $u.Guests) guests"; I = '10230-icon-service-Users'; M = 'Entra ID - Users (types, domains, auth, titles)' } }
        if ($l) { $areas += @{ T = 'Licences'; V = "$($l.Products.Count) products"; S = "$(& $n $l.Used) of $(& $n $l.Units) units in use"; I = 'SKU'; M = 'Entra ID - Licenses (SKUs)' } }
        if ($g) { $areas += @{ T = 'Groups'; V = (& $n $g.Total); S = "$(Format-AdPct $g.OnPrem $g.Total) synced from on-premises"; I = '10223-icon-service-Groups'; M = 'Entra ID - Groups (all)' } }
        if ($g) { $areas += @{ T = 'Group owners'; V = (& $n $g.Owners.Count); S = 'people owning groups'; I = '10223-icon-service-GroupOwner'; M = 'Entra ID - Group owners' } }
        if ($u) { $areas += @{ T = 'Departments'; V = "$(@($u.Departments | Where-Object { $_.Name -ne '(no department)' }).Count)"; S = 'from the user attribute'; I = 'department'; M = 'Entra ID - Organization Department Officelocation chart' } }
        if ($u) { $areas += @{ T = 'Office locations'; V = "$(@($u.Offices | Where-Object { $_.Name -ne '(no office)' }).Count)"; S = 'from the user attribute'; I = 'office-location'; M = 'Entra ID - Organization Department Officelocation chart' } }
        if ($d) { $areas += @{ T = 'Domains'; V = "$($d.Total)"; S = "$($d.Federated) federated · $($d.Managed) managed"; I = '10222-icon-service-Entra-Domain-Services'; M = 'Entra ID - Domains' } }
        if ($r) { $areas += @{ T = 'Directory roles'; V = "$($r.Roles.Count) roles"; S = "$($r.Total) assignments · $($r.Eligible) eligible"; I = '10340-icon-service-Entra-Identity-Roles-and-Administrators'; M = 'Entra ID - RBAC roles by category' } }
        if ($ca) { $areas += @{ T = 'Conditional Access'; V = "$($ca.Total) policies"; S = "$($ca.Enabled) enabled · $($ca.ReportOnly) report-only"; I = '10233-icon-service-Conditional-Access'; M = 'Entra ID - Conditional Access policies' } }
        if ($a) { $areas += @{ T = 'App registrations'; V = (& $n $a.Total); S = "$(& $n $a.HighRisk) marked high risk"; I = '10232-icon-service-App-Registrations'; M = 'Entra ID - App registrations' } }
        if ($e) { $areas += @{ T = 'Enterprise apps'; V = (& $n $e.Total); S = "$(& $n $e.Sso) with single sign-on"; I = '10225-icon-service-Enterprise-Applications'; M = 'Entra ID - Enterprise apps' } }
        if ($f.Sspr -or ($u -and $u.HasRegistration)) {
            $sub = if ($u -and $u.Members) { "$(Format-AdPct $u.Sspr $u.Members) of members registered" } else { 'configuration' }
            $areas += @{ T = 'Password reset (SSPR)'; V = $(if ($u) { (& $n $u.Sspr) } else { '' }); S = $sub; I = 'sspr-user-lock'; M = 'Entra ID - Password reset (SSPR)' }
        }

        $m = New-AdMap -Facts $f -Area 'Overview' -Sub "$($f.Tenant.Domain) · $($f.Tenant.Env)"
        $sb = $m.Sb; $y0 = $m.Y + 10
        $cardW = 380; $cardH = 84; $gapY = 16; $busGap = 40
        $left = @(); $right = @()
        for ($i = 0; $i -lt $areas.Count; $i++) { if ($i -lt [math]::Ceiling($areas.Count / 2)) { $left += $areas[$i] } else { $right += $areas[$i] } }
        $rows = [math]::Max($left.Count, $right.Count)
        $colH = $rows * $cardH + ($rows - 1) * $gapY
        $xL = 48; $xT = $xL + $cardW + 2 * $busGap; $tW = $m.W - 2 * ($cardW + 2 * $busGap) - 96; $xR = $xT + $tW + 2 * $busGap
        $busL = $xL + $cardW + $busGap; $busR = $xR - $busGap
        $tH = 220; $tY = $y0 + ($colH - $tH) / 2; $tC = $tY + $tH / 2
        $line = { param($x1, $y1, $x2, $y2) [void]$sb.AppendLine("<line x1='$([math]::Round($x1,1))' y1='$([math]::Round($y1,1))' x2='$([math]::Round($x2,1))' y2='$([math]::Round($y2,1))' stroke='#B8C4D2' stroke-width='2'/>") }

        # connectors first so the cards sit on top
        foreach ($side in @(@{ L = $left; X = $xL; Bus = $busL; Edge = $xL + $cardW }, @{ L = $right; X = $xR; Bus = $busR; Edge = $xR })) {
            if (-not $side.L.Count) { continue }
            $first = $y0 + $cardH / 2; $last = $y0 + ($side.L.Count - 1) * ($cardH + $gapY) + $cardH / 2
            & $line $side.Bus ([math]::Min($first, $tC)) $side.Bus ([math]::Max($last, $tC))
            for ($i = 0; $i -lt $side.L.Count; $i++) { $cy = $y0 + $i * ($cardH + $gapY) + $cardH / 2; & $line $side.Edge $cy $side.Bus $cy }
        }
        & $line $busL $tC $xT $tC
        if ($right.Count) { & $line ($xT + $tW) $tC $busR $tC }

        # tenant
        Add-AdRect $sb $xT $tY $tW $tH $AC.Navy 12
        Add-AdIcon $sb ($xT + ($tW - 64) / 2) ($tY + 24) 64 (& $ic 'Azure-Active-Directory') '#FFFFFF'
        Add-AdText $sb ($xT + $tW / 2) ($tY + 128) $f.Tenant.Name 22 '#FFFFFF' '700' 'middle' 30
        Add-AdText $sb ($xT + $tW / 2) ($tY + 154) $f.Tenant.Domain 13 $AC.HeadSub 'normal' 'middle' 44
        if ($f.Tenant.Id) { Add-AdText $sb ($xT + $tW / 2) ($tY + 178) "Tenant $($f.Tenant.Id)" 11 $AC.HeadMuted 'normal' 'middle' 50 }

        foreach ($side in @(@{ L = $left; X = $xL }, @{ L = $right; X = $xR })) {
            for ($i = 0; $i -lt $side.L.Count; $i++) {
                $ar = $side.L[$i]; $cy = $y0 + $i * ($cardH + $gapY)
                if ($ar.M) { Open-AdLink $sb $ar.M "Open the $($ar.T) map" }
                Add-AdCard $sb $side.X $cy $cardW $cardH
                Add-AdIcon $sb ($side.X + 16) ($cy + 18) 48 (& $ic $ar.I)
                Add-AdText $sb ($side.X + 80) ($cy + 32) $ar.T 13 $AC.Muted '600'
                Add-AdText $sb ($side.X + $cardW - 18) ($cy + 34) $ar.V 20 '' '700' 'end'
                Add-AdText $sb ($side.X + 80) ($cy + 60) $ar.S 13 '' 'normal' 'start' 40
                if ($ar.M) { Close-AdLink $sb }
            }
        }
        $bottom = $y0 + [math]::Max($colH, $tH)
        return (Complete-AdMap -Map $m -Bottom $bottom -Source 'Autodoc export' -MapLabel 'Overview' -FileName 'EntraID - Hub' -RemovePattern '*Hub*.svg' -SourceFolder $SourceFolder)
    }

    # ---- index ----
    $cols = @()
    if ($l) {
        $cols += @{ T = 'Licences'; C = "$($l.Products.Count) + $($l.FreeTrial.Count) free"; M = @(, @('Licences map', 'Entra ID - Licenses (SKUs)'))
            I = @($l.Products | Select-Object -First 5 | ForEach-Object { , @($_.Name, "$(& $n $_.Consumed) / $(& $n $_.Enabled)") }) }
    }
    if ($u) {
        $it = @(@('Members', (& $n $u.Members)), @('Guests', (& $n $u.Guests)), @('Disabled', (& $n $u.Disabled)))
        if ($u.HasSignIn) { $it += , @('Never signed in', (& $n $u.Never)) }
        if ($u.HasRegistration) { $it += , @('MFA registered', (& $n $u.Mfa)) }
        $cols += @{ T = 'Users'; C = (& $n $u.Total); M = @(, @('Users map', 'Entra ID - Users (types, domains, auth, titles)')); I = $it }
    }
    if ($g) {
        $cols += @{ T = 'Groups'; C = (& $n $g.Total); M = @(@('Groups map', 'Entra ID - Groups (all)'), @('Group owners map', 'Entra ID - Group owners'))
            I = @(@('Security', (& $n $g.Security)), @('Microsoft 365', (& $n $g.M365)), @('Dynamic', (& $n $g.Dynamic)), @('Without owner', (& $n $g.NoOwner)), @('Empty', (& $n $g.Empty))) }
    }
    if ($u) {
        $deps = @($u.Departments | Where-Object { $_.Name -ne '(no department)' })
        $offs = @($u.Offices | Where-Object { $_.Name -ne '(no office)' })
        $cols += @{ T = 'Organisation'; C = "$($deps.Count) × $($offs.Count)"; M = @(, @('Organisation map', 'Entra ID - Organization Department Officelocation chart'))
            I = @($deps | Select-Object -First 5 | ForEach-Object { , @($_.Name, (& $n $_.Count)) }) }
    }
    if ($ca) {
        $cols += @{ T = 'Conditional Access'; C = "$($ca.Total)"; M = @(, @('Conditional Access map', 'Entra ID - Conditional Access policies'))
            I = @($ca.Policies | Select-Object -First 5 | ForEach-Object { , @($_.Name, $_.State) }) }
    }
    if ($r) {
        $cols += @{ T = 'Directory roles'; C = "$($r.Roles.Count) roles"; M = @(@('Directory roles map', 'Entra ID - RBAC roles by category'), @('Privileged access map', 'Entra ID - Privileged access'))
            I = @($r.Roles | Select-Object -First 5 | ForEach-Object { , @($_.Role, "$($_.Active + $_.Eligible)") }) }
    }
    if ($a) {
        $cols += @{ T = 'App registrations'; C = (& $n $a.Total); M = @(, @('App registrations map', 'Entra ID - App registrations'))
            I = @(@('Multi-tenant', (& $n $a.MultiTenant)), @('Expired credentials', (& $n $a.Expired.Count)), @('Expires within 30 days', (& $n $a.ExpiresSoon.Count)), @('Without owner', (& $n $a.NoOwner)), @('Marked high risk', (& $n $a.HighRisk))) }
    }
    if ($e) {
        $it = @(@('Single sign-on', (& $n $e.Sso)), @('Used, last 30 days', (& $n $e.Used30)), @('Disabled', (& $n $e.Disabled)), @('Assignment required', (& $n $e.AssignmentRequired)))
        $cols += @{ T = 'Enterprise apps'; C = (& $n $e.Total); M = @(, @('Enterprise apps map', 'Entra ID - Enterprise apps')); I = $it }
    }
    if ($d) {
        $cols += @{ T = 'Domains'; C = "$($d.Total)"; M = @(, @('Domains map', 'Entra ID - Domains'))
            I = @($d.Domains | Select-Object -First 5 | ForEach-Object { , @($_.Name, $_.Type) }) }
    }
    if ($f.Limits.Count) {
        $cols += @{ T = 'Service limits'; C = "$($f.Limits.Count)"; M = @(, @('Service limits map', 'Entra ID - Service limits'))
            I = @($f.Limits | Sort-Object { - [double]$_.PercentUsed } | Select-Object -First 5 | ForEach-Object { , @("$($_.Label)", "$($_.PercentUsed)%") }) }
    }

    $m = New-AdMap -Facts $f -Area 'Overview index' -Sub 'Every area with its largest items – each card points to the map with the detail'
    $sb = $m.Sb; $y = $m.Y; $gap = 16; $per = 4
    $cw = ($m.Inner - ($per - 1) * $gap) / $per; $chh = 250
    for ($i = 0; $i -lt $cols.Count; $i++) {
        $cx = $m.X + ($i % $per) * ($cw + $gap); $cy = $y + [math]::Floor($i / $per) * ($chh + $gap)
        $col = $cols[$i]
        $links = @($col.M)
        Open-AdLink $sb $links[0][1] "Open the $($links[0][0])"
        Add-AdCard $sb $cx $cy $cw $chh
        Add-AdRect $sb $cx $cy $cw 4 $AC.Primary 2
        Add-AdText $sb ($cx + 18) ($cy + 34) $col.T 15 '' '700' 'start' 22
        Add-AdText $sb ($cx + $cw - 18) ($cy + 34) $col.C 15 $AC.Primary '700' 'end'
        $iy = $cy + 64
        foreach ($it in @($col.I)) {
            Add-AdText $sb ($cx + 18) $iy "$($it[0])" 13 '' 'normal' 'start' 26
            Add-AdText $sb ($cx + $cw - 18) $iy "$($it[1])" 13 '' '600' 'end'
            [void]$sb.AppendLine("<line x1='$([math]::Round($cx + 18,1))' y1='$($iy + 9)' x2='$([math]::Round($cx + $cw - 18,1))' y2='$($iy + 9)' stroke='$($AC.LineSoft)'/>")
            $iy += 28
        }
        Close-AdLink $sb
        # one link per map under the card
        $lx = $cx + 18
        foreach ($lk in $links) {
            Open-AdLink $sb $lk[1] "Open the $($lk[0])"
            Add-AdText $sb $lx ($cy + $chh - 18) "→ $($lk[0])" 12 $AC.Primary '600'
            Close-AdLink $sb
            $lx += [math]::Round(("→ $($lk[0])").Length * 12 * 0.56) + 16
        }
    }
    $y += [math]::Ceiling($cols.Count / $per) * ($chh + $gap)
    Complete-AdMap -Map $m -Bottom $y -Source 'Autodoc export' -MapLabel 'Overview index' -FileName 'Entra ID - Overview index' -RemovePattern '*Overview*.svg' -SourceFolder $SourceFolder
}
