# Autodoc v1.0
function Build-KpiDashboardSvg {
    <#
        One-page dashboard of the tenant: four headline figures and eight
        area cards. Facts only - recommendations live in the separate
        Rekommendation files. Values come from Get-AdFacts so the dashboard,
        the Excel dashboard and the Word summary show the same numbers.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $AC = $script:AdC
    $envText = if ($f.Tenant.Env) { $f.Tenant.Env } else { 'Cloud' }
    $m = New-AdMap -Facts $f -Area 'Dashboard' -Sub "$($f.Tenant.Domain) · $envText · export $($f.Tenant.ExportDate)"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y
    $gap = 16; $w4 = ($m.Inner - 3 * $gap) / 4
    $n = { param($v) Format-AdNum $v }

    # ---- headline figures ----
    $u = $f.Users; $l = $f.Licences
    $tiles = @()
    if ($u) { $tiles += @{ L = 'Users'; V = (& $n $u.Total); S = "$(& $n $u.Members) members · $(& $n $u.Guests) guests"; B = $null } }
    if ($u -and $u.HasRegistration -and $u.Members) {
        $p = 100 * $u.Mfa / $u.Members
        $tiles += @{ L = 'MFA registered'; V = (Format-AdPct $u.Mfa $u.Members); S = "$(& $n $u.Mfa) of $(& $n $u.Members) members"; B = $p; BC = (Get-AdMfaColor $p) }
    }
    if ($l -and $l.Units) {
        $p = 100 * $l.Used / $l.Units
        $tiles += @{ L = 'Licence units used'; V = (Format-AdPct $l.Used $l.Units); S = "$(& $n $l.Used) of $(& $n $l.Units) · $($l.Products.Count) products"; B = $p; BC = (Get-AdStatusColor $p) }
    }
    # the headline tiles share the full width (two or three of them, depending on the data)
    $i = 0
    $wt = if ($tiles.Count) { ($m.Inner - ($tiles.Count - 1) * $gap) / $tiles.Count } else { $w4 }
    $tileMaps = @{ 'Users' = 'Entra ID - Users (types, domains, auth, titles)'; 'MFA registered' = 'Entra ID - Users (types, domains, auth, titles)'; 'Licence units used' = 'Entra ID - Licenses (SKUs)' }
    foreach ($t in $tiles) {
        $tm = $tileMaps["$($t.L)"]; if ($tm) { Open-AdLink $sb $tm "Open the $($t.L) map" }
        Add-AdKpi $sb ($x0 + $i * ($wt + $gap)) $y $wt 140 $t.L $t.V $t.S '' $t.B $t.BC
        if ($tm) { Close-AdLink $sb }
        $i++
    }
    if ($tiles.Count) { $y += 140 + 24 }

    # ---- area cards ----
    $cards = @()
    if ($u) {
        $cards += @{ T = 'User status'; M = 'Entra ID - Users (types, domains, auth, titles)'; N = ''; R = @(
                @{ L = 'Enabled'; V = "$(& $n $u.Enabled) · $(Format-AdPct $u.Enabled $u.Total)"; N = $u.Enabled; C = $AC.Primary }
                @{ L = 'Disabled'; V = "$(& $n $u.Disabled) · $(Format-AdPct $u.Disabled $u.Total)"; N = $u.Disabled; C = $AC.Neutral }); No = $(if ($u.HasSignIn) { "$(& $n $u.Never) accounts have never signed in" } else { '' }) }
    }
    $g = $f.Groups
    if ($g) {
        $cards += @{ T = 'Groups'; M = 'Entra ID - Groups (all)'; N = (& $n $g.Total); R = @(
                @{ L = 'Security'; V = (& $n $g.Security); N = $g.Security; C = $AC.Primary }
                @{ L = 'Microsoft 365'; V = (& $n $g.M365); N = $g.M365; C = $AC.Light }
                @{ L = 'Dynamic'; V = (& $n $g.Dynamic); N = $g.Dynamic; C = $AC.Warn }); No = "$(Format-AdPct $g.OnPrem $g.Total) synced from on-premises AD" }
    }
    $ca = $f.CA
    if ($ca) {
        $cards += @{ T = 'Conditional Access'; M = 'Entra ID - Conditional Access policies'; N = (& $n $ca.Total); R = @(
                @{ L = 'Enabled'; V = (& $n $ca.Enabled); N = $ca.Enabled; C = $AC.Good }
                @{ L = 'Report-only'; V = (& $n $ca.ReportOnly); N = $ca.ReportOnly; C = $AC.Warn }
                @{ L = 'Disabled'; V = (& $n $ca.Disabled); N = $ca.Disabled; C = $AC.Neutral }); No = '' }
    }
    $r = $f.Rbac
    if ($r) {
        $cards += @{ T = 'Directory roles'; M = 'Entra ID - RBAC roles by category'; N = (& $n $r.Total); R = @(
                @{ L = 'Active assignments'; V = (& $n $r.Active); N = $r.Active; C = $AC.Primary }
                @{ L = 'Eligible (PIM)'; V = (& $n $r.Eligible); N = $r.Eligible; C = $AC.Light }); No = "$($r.Roles.Count) roles in use · $($r.Privileged.Count) privileged assignments" }
    }
    $a = $f.Apps
    if ($a) {
        $cards += @{ T = 'App registrations'; M = 'Entra ID - App registrations'; N = (& $n $a.Total); R = @(
                @{ L = 'Single-tenant'; V = (& $n $a.SingleTenant); N = $a.SingleTenant; C = $AC.Primary }
                @{ L = 'Multi-tenant'; V = (& $n $a.MultiTenant); N = $a.MultiTenant; C = $AC.Light }); No = "$(& $n $a.HighRisk) marked high risk"; NC = $(if ($a.HighRisk) { $AC.Bad } else { '' }) }
    }
    $e = $f.EntApps
    if ($e) {
        $cards += @{ T = 'Enterprise apps'; M = 'Entra ID - Enterprise apps'; N = (& $n $e.Total); R = @(
                @{ L = 'Single sign-on configured'; V = "$(& $n $e.Sso) · $(Format-AdPct $e.Sso $e.Total)"; N = $e.Sso; C = $AC.Good }
                @{ L = 'Without single sign-on'; V = (& $n ($e.Total - $e.Sso)); N = ($e.Total - $e.Sso); C = $AC.Neutral }); No = "$(& $n $e.Used30) used in the last 30 days" }
    }
    $iv = $f.Intune
    if ($iv -or $f.Tenant.Devices) {
        $rows = @(@{ L = 'Devices in Entra ID'; V = (& $n $f.Tenant.Devices) })
        if ($iv) { $rows += @{ L = 'Managed by Intune'; V = (& $n $iv.Managed) }; $rows += @{ L = 'Not compliant'; V = (& $n $iv.NonCompliant) } }
        $cards += @{ T = 'Devices'; N = (& $n $f.Tenant.Devices); R = $rows; No = $(if ($iv) { "$(& $n $iv.NotEncrypted) computers not encrypted" } else { '' }); NC = $(if ($iv -and $iv.NotEncrypted) { $AC.WarnText } else { '' }) }
    }
    if ($l) {
        $near = @($l.Products | Where-Object { $_.Util -ge 90 })
        $cards += @{ T = 'Licences'; M = 'Entra ID - Licenses (SKUs)'; N = "$($l.Products.Count)"; R = @(
                @{ L = 'Purchased products'; V = "$($l.Products.Count)" }
                @{ L = 'Free and trial products'; V = "$($l.FreeTrial.Count)" }
                @{ L = '90% or more used'; V = "$($near.Count)" }); No = (($near | Select-Object -First 3 | ForEach-Object Name) -join ', ') }
    }

    $ch = 196; $i = 0
    foreach ($c in $cards) {
        $cx = $x0 + ($i % 4) * ($w4 + $gap); $cy = $y + [math]::Floor($i / 4) * ($ch + $gap)
        if ($c.M) { Open-AdLink $sb $c.M "Open the $($c.T) map" }
        Add-AdSummaryCard $sb $cx $cy $w4 $ch $c.T $c.N $c.R $c.No $c.NC
        if ($c.M) { Close-AdLink $sb }
        $i++
    }
    $y += [math]::Ceiling($cards.Count / 4) * ($ch + $gap)

    Complete-AdMap -Map $m -Bottom $y -Source 'Autodoc export' -MapLabel 'Entra ID dashboard' -FileName 'Entra ID - Dashboard' -RemovePattern '*ashboard*.svg' -SourceFolder $SourceFolder
}
