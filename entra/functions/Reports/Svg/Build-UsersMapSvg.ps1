# Autodoc v1.0
function Build-UsersMapSvg {
    <#
        Users: types and status, last interactive sign-in, authentication
        methods besides password, the most common job titles and the UPN
        domains in use.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $u = $f.Users
    if (-not $u) { Write-Host "No user data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'Users' -Sub 'Types, sign-in activity, authentication methods and job titles'
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16

    $tiles = @(
        @{ L = 'Users'; V = (& $n $u.Total); S = "$(& $n $u.Members) members · $(& $n $u.Guests) guests" }
        @{ L = 'Enabled'; V = (& $n $u.Enabled); S = "$(& $n $u.Disabled) disabled" }
    )
    if ($u.HasSignIn -and $u.SignInKnown) {
        $inactive = $u.D365 + $u.OverYear
        $tiles += @{ L = 'Signed in, last 30 days'; V = (Format-AdPct $u.D30 $u.SignInKnown); S = "$(& $n $u.D30) accounts" }
        $tiles += @{ L = 'Inactive 90 days or more'; V = (& $n $inactive); S = "$(& $n $u.D365) under a year · $(& $n $u.OverYear) over" }
        $tiles += @{ L = 'Never signed in'; V = (& $n $u.Never); S = "$(Format-AdPct $u.Never $u.SignInKnown) of all accounts" }
    }
    $tw = ($m.Inner - ($tiles.Count - 1) * $gap) / $tiles.Count
    for ($i = 0; $i -lt $tiles.Count; $i++) { Add-AdKpi $sb ($x0 + $i * ($tw + $gap)) $y $tw 120 $tiles[$i].L $tiles[$i].V $tiles[$i].S }
    $y += 120 + 24

    $pw = ($m.Inner - $gap) / 2; $xR = $x0 + $pw + $gap
    $ph = 330

    # sign-in panel
    Add-AdCard $sb $x0 $y $pw $ph
    Add-AdPanelTitle $sb ($x0 + 24) ($y + 36) 'Last interactive sign-in'
    if ($u.HasSignIn) {
        $segs = @(
            @{ L = 'Last 30 days'; V = $u.D30; C = $AC.Primary }
            @{ L = '31–90 days ago'; V = $u.D90; C = $AC.Light }
            @{ L = '91–365 days ago'; V = $u.D365; C = $AC.Warn }
            @{ L = 'Over a year ago'; V = $u.OverYear; C = $AC.Bad }
            @{ L = 'Never'; V = $u.Never; C = $AC.Neutral }
        )
        Add-AdStacked $sb ($x0 + 24) ($y + 58) ($pw - 48) 18 $segs
        $ly = $y + 100
        foreach ($s in $segs) { Add-AdLegendRow $sb ($x0 + 24) $ly ($pw - 48) $s.C $s.L (& $n $s.V); $ly += 28 }
        Add-AdText $sb ($x0 + 24) ($y + $ph - 24) "$(& $n $u.PasswordNeverExpires) accounts have a password that never expires" 13 $AC.Muted
    }
    else { Add-AdText $sb ($x0 + 24) ($y + 70) 'Sign-in activity was not part of this export.' 13 $AC.Muted }

    # methods panel
    Add-AdCard $sb $xR $y $pw $ph
    Add-AdPanelTitle $sb ($xR + 24) ($y + 36) 'Authentication methods besides password' 'users with the method' ($pw - 48)
    $ry = $y + 56
    $meth = @($u.Methods | Select-Object -First 6)
    foreach ($mm in $meth) { Add-AdBarRow $sb ($xR + 24) $ry ($pw - 48) $mm.Name (& $n $mm.Count) (100 * $mm.Count / [math]::Max(1, $u.Total)); $ry += 40 }
    if (-not $meth.Count) { Add-AdText $sb ($xR + 24) ($y + 70) 'No methods besides password are registered.' 13 $AC.Muted }
    Add-AdText $sb ($xR + 24) ($y + $ph - 24) "$(& $n $u.PasswordOnly) members have only a password" 13 $(if ($u.PasswordOnly) { $AC.Bad } else { $AC.Muted }) '600'
    $y += $ph + $gap

    # titles panel
    $titles = @($u.Titles | Select-Object -First 8)
    $ph2 = 90 + [math]::Max(1, $titles.Count) * 40
    Add-AdCard $sb $x0 $y $pw $ph2
    Add-AdPanelTitle $sb ($x0 + 24) ($y + 36) 'Top job titles' "$(& $n $u.Titles.Count) titles" ($pw - 48)
    $ry = $y + 56; $top = if ($titles.Count) { $titles[0].Count } else { 1 }
    foreach ($t in $titles) { Add-AdBarRow $sb ($x0 + 24) $ry ($pw - 48) $t.Name (& $n $t.Count) (100 * $t.Count / $top) $AC.Light; $ry += 40 }
    if ($u.NoTitle) { Add-AdText $sb ($x0 + 24) ($y + $ph2 - 20) "$(& $n $u.NoTitle) users have no job title" 13 $AC.Muted }

    # domains panel
    $doms = @($u.Domains | Select-Object -First 8)
    Add-AdCard $sb $xR $y $pw $ph2
    Add-AdPanelTitle $sb ($xR + 24) ($y + 36) 'Sign-in names by domain' 'users' ($pw - 48)
    $ry = $y + 56
    foreach ($d in $doms) { Add-AdBarRow $sb ($xR + 24) $ry ($pw - 48) $d.Name (& $n $d.Count) (100 * $d.Count / [math]::Max(1, $u.Total)); $ry += 40 }
    $y += $ph2

    Complete-AdMap -Map $m -Bottom $y -Source 'UserInformation, UserSignInActivity, UserRegistrationDetails' -MapLabel 'Users' -FileName 'Entra ID - Users (types, domains, auth, titles)' -RemovePattern '*Users (*.svg' -SourceFolder $SourceFolder
}
