# Autodoc v1.0
function Build-EnterpriseAppMapSvg {
    <#
        Enterprise apps (service principals): single sign-on, recent use,
        origin and access control, then every app that uses single sign-on.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $e = $f.EntApps
    if (-not $e) { Write-Host "No enterprise app data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'Enterprise apps' -Sub "$(& $n $e.Total) service principals · single sign-on, use and access control"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    $tiles = @(
        , @('Enterprise apps', (& $n $e.Total), 'service principals', '')
        , @('Single sign-on', (& $n $e.Sso), "$(Format-AdPct $e.Sso $e.Total) of all apps", '')
        , @('Used, last 30 days', (& $n $e.Used30), "$(& $n ($e.Total - $e.Used30)) without recent sign-in", '')
        , @('Disabled', (& $n $e.Disabled), 'service principal turned off', '')
        , @('Without owner', (& $n $e.NoOwner), "$(Format-AdPct $e.NoOwner $e.Total) of all apps", $(if ($e.NoOwner) { $AC.Bad } else { '' }))
    )
    $tw = ($m.Inner - 4 * $gap) / 5
    for ($i = 0; $i -lt 5; $i++) { Add-AdKpi $sb ($x0 + $i * ($tw + $gap)) $y $tw 120 $tiles[$i][0] $tiles[$i][1] $tiles[$i][2] $tiles[$i][3] }
    $y += 120 + 24

    $w3 = ($m.Inner - 2 * $gap) / 3; $ph = 260
    $palette = @($AC.Primary, '#3F8AD1', $AC.Warn, '#5A3C9A', $AC.Good, $AC.Light)
    $segs = @(); $i = 0
    foreach ($kv in @($e.SsoTypes.GetEnumerator() | Sort-Object { - $_.Value })) { $segs += @{ L = $kv.Key; V = $kv.Value; C = $palette[$i % $palette.Count] }; $i++ }
    $segs += @{ L = 'No single sign-on'; V = $e.Total - $e.Sso; C = $AC.Line }
    Add-AdCard $sb $x0 $y $w3 $ph
    Add-AdPanelTitle $sb ($x0 + 24) ($y + 36) 'Single sign-on'
    Add-AdStacked $sb ($x0 + 24) ($y + 56) ($w3 - 48) 16 $segs
    $ly = $y + 96
    foreach ($s in $segs) { Add-AdLegendRow $sb ($x0 + 24) $ly ($w3 - 48) $s.C $s.L (& $n $s.V); $ly += 26 }

    $xm = $x0 + $w3 + $gap
    Add-AdCard $sb $xm $y $w3 $ph
    Add-AdPanelTitle $sb ($xm + 24) ($y + 36) 'Origin'
    Add-AdStacked $sb ($xm + 24) ($y + 56) ($w3 - 48) 16 @(@{ V = $e.External; C = $AC.Light }, @{ V = $e.ThisOrg; C = $AC.Primary })
    Add-AdLegendRow $sb ($xm + 24) ($y + 96) ($w3 - 48) $AC.Light 'Microsoft or external publisher' (& $n $e.External)
    Add-AdLegendRow $sb ($xm + 24) ($y + 122) ($w3 - 48) $AC.Primary 'Registered in this tenant' (& $n $e.ThisOrg)

    $xr = $x0 + 2 * ($w3 + $gap)
    Add-AdCard $sb $xr $y $w3 $ph
    Add-AdPanelTitle $sb ($xr + 24) ($y + 36) 'Access control'
    Add-AdLegendRow $sb ($xr + 24) ($y + 70) ($w3 - 48) $AC.Primary 'User assignment required' (& $n $e.AssignmentRequired)
    Add-AdLegendRow $sb ($xr + 24) ($y + 96) ($w3 - 48) $AC.Neutral 'Open to all users' (& $n ($e.Total - $e.AssignmentRequired))
    Add-AdLegendRow $sb ($xr + 24) ($y + 122) ($w3 - 48) $AC.Neutral 'Disabled service principals' (& $n $e.Disabled)
    $y += $ph + 30

    if ($e.SsoApps.Count) {
        Add-AdText $sb $x0 ($y + 4) "Apps with single sign-on · $($e.SsoApps.Count)" 15 '' '700'
        $y += 16
        $cols = @(@{ H = 'App'; W = 700 }, @{ H = 'Single sign-on'; W = 340 }, @{ H = 'Used, last 30 days'; W = 264 })
        $rows = [System.Collections.Generic.List[object]]::new()
        foreach ($x in $e.SsoApps) { $rows.Add(@(@{ T = $x.Name; B = $true }, $x.Sso, $(if ($x.Used) { @{ T = 'Yes'; C = $AC.Good; B = $true } } else { @{ T = 'No'; C = $AC.Muted } }))) }
        $y = Add-AdTable $sb $x0 $y $cols $rows 30 12
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'EnterpriseApps' -MapLabel 'Enterprise apps' -FileName 'Entra ID - Enterprise apps' -RemovePattern '*Enterprise apps*.svg' -SourceFolder $SourceFolder
}
