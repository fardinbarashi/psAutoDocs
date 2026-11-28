# Autodoc v1.0
function Build-AppRegMapSvg {
    <#
        App registrations: credential health, ownership and reach. Expired and
        soon-expiring credentials are listed in full below the summary, then a
        table of every app registration.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $a = $f.Apps
    if (-not $a) { Write-Host "No app registration data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $m = New-AdMap -Facts $f -Area 'App registrations' -Sub "$(& $n $a.Total) app registrations · credential health, ownership and reach"
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    $tiles = @(
        , @('App registrations', (& $n $a.Total), "$(& $n $a.Graph) use Microsoft Graph", '')
        , @('Expired', (& $n $a.Expired.Count), 'secret or certificate', $(if ($a.Expired.Count) { $AC.Bad } else { '' }))
        , @('Expires ≤ 30 days', (& $n $a.ExpiresSoon.Count), 'secret or certificate', $(if ($a.ExpiresSoon.Count) { $AC.WarnText } else { '' }))
        , @('Without owner', (& $n $a.NoOwner), "$(Format-AdPct $a.NoOwner $a.Total) of all apps", $(if ($a.NoOwner) { $AC.Bad } else { '' }))
        , @('Multi-tenant', (& $n $a.MultiTenant), 'can be used by other tenants', '')
        , @('Public client', (& $n $a.PublicClient), 'mobile and desktop flows', '')
    )
    $apps = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'AppRegEnterpriseApps' | Sort-Object AppName)
    # each card filters the table of every app registration further down (in a browser)
    $tileKeys = @('*', 'expired', 'soon', 'noowner', 'multi', 'public')
    $tw = ($m.Inner - 5 * $gap) / 6
    for ($i = 0; $i -lt 6; $i++) {
        if ($apps.Count) { Open-AdFilter $sb 'app' $tileKeys[$i] $(if ($i -eq 0) { 'Click to show every app registration' } else { 'Click to show only these app registrations in the table below - click again to show all' }) }
        Add-AdKpi $sb ($x0 + $i * ($tw + $gap)) $y $tw 120 $tiles[$i][0] $tiles[$i][1] $tiles[$i][2] $tiles[$i][3]
        if ($apps.Count) { Close-AdFilter $sb }
    }
    $y += 120 + 24

    $wl = $m.Inner * 0.62; $wr = $m.Inner - $wl - $gap; $xr = $x0 + $wl + $gap
    $ownCell = { param($o) if ($o) { @{ T = 'Yes'; C = $AC.Good; B = $true } } else { @{ T = 'None'; C = $AC.Bad; B = $true } } }
    $credH = 300
    Add-AdCard $sb $xr $y $wr $credH
    Add-AdPanelTitle $sb ($xr + 24) ($y + 36) 'Credentials'
    $ry = $y + 56
    foreach ($c2 in @(@('Client secrets', $a.Secrets), @('Certificates', $a.Certificates), @('No credentials', $a.NoCredentials))) {
        Add-AdBarRow $sb ($xr + 24) $ry ($wr - 48) $c2[0] (& $n $c2[1]) (100 * $c2[1] / [math]::Max(1, $a.Total)); $ry += 42
    }
    Add-AdText $sb ($xr + 24) ($ry + 4) "$(& $n $a.Both) apps have both a secret and a certificate." 12 $AC.Muted
    Add-AdText $sb ($xr + 24) ($y + $credH - 64) 'Sign-in audience' 13 $AC.Muted '600'
    Add-AdStacked $sb ($xr + 24) ($y + $credH - 52) ($wr - 48) 12 @(@{ V = $a.SingleTenant; C = $AC.Primary }, @{ V = $a.MultiTenant; C = $AC.Light })
    Add-AdText $sb ($xr + 24) ($y + $credH - 20) "This tenant · $(& $n $a.SingleTenant)     Multi-tenant · $(& $n $a.MultiTenant)" 12 $AC.Muted

    # expired + soon (first rows beside the credentials card, full lists below)
    $cols = @(@{ H = 'App'; W = $wl * 0.5 }, @{ H = 'Date'; W = $wl * 0.22 }, @{ H = 'Permissions'; W = $wl * 0.14; A = 'end' }, @{ H = 'Owner'; W = $wl * 0.14 })
    $listRows = { param($list) $rr = [System.Collections.Generic.List[object]]::new(); foreach ($x in $list) { $rr.Add(@(@{ T = $x.App; B = $true }, $x.Date, "$($x.Permissions)", (& $ownCell $x.Owner))) }; , $rr }
    Add-AdText $sb $x0 ($y + 16) "Expired credentials · $($a.Expired.Count) apps, oldest first" 15 '' '700'
    $ey = Add-AdTable $sb $x0 ($y + 28) $cols (& $listRows @($a.Expired)) 28 12
    $y = [math]::Max($ey, $y + $credH) + 28
    Add-AdText $sb $x0 ($y + 4) "Expires within 30 days · $($a.ExpiresSoon.Count) apps, soonest first" 15 '' '700'
    $y = Add-AdTable $sb $x0 ($y + 16) $cols (& $listRows @($a.ExpiresSoon)) 28 12
    $y += 30

    # every app
    if ($apps.Count) {
        Add-AdText $sb $x0 ($y + 4) "All app registrations · $(& $n $apps.Count)" 15 '' '700'
        Add-AdFilterInfo $sb ($x0 + $m.Inner) ($y + 4) 'app' 'Click a box at the top to show only those app registrations'
        $y += 16
        $cols = @(@{ H = 'App'; W = 330 }, @{ H = 'Audience'; W = 170 }, @{ H = 'Credentials'; W = 170 }, @{ H = 'Nearest expiry'; W = 150 }, @{ H = 'Owner'; W = 90 }, @{ H = 'API permissions'; W = 394 })
        $rows = [System.Collections.Generic.List[object]]::new(); $keys = [System.Collections.Generic.List[string]]::new()
        foreach ($x in $apps) {
            $k = @()
            if ("$($x.CredentialExpired)" -eq 'Yes') { $k += 'expired' }
            if ("$($x.CredentialExpiresWithin30Days)" -eq 'Yes') { $k += 'soon' }
            if ("$($x.OwnerInfo)" -match 'Missing|^None$|^$') { $k += 'noowner' }
            if ("$($x.SignInAudience)" -ne 'AzureADMyOrg') { $k += 'multi' }
            if ("$($x.PublicClient)" -match '^(Yes|True)$') { $k += 'public' }
            $keys.Add(($k -join ' '))
            $aud = if ("$($x.SignInAudience)" -eq 'AzureADMyOrg') { 'This tenant' } else { 'Multi-tenant' }
            $cr = @(); if ("$($x.HasSecrets)" -eq 'Yes') { $cr += "$($x.SecretCount) secret" }; if ("$($x.HasCertificates)" -eq 'Yes') { $cr += "$($x.CertificateCount) cert" }
            $exp = "$($x.NearestCredentialExpiry)"; if ($exp -notmatch '^\d') { $exp = if ("$($x.NearestSecretExpiry)" -match '^\d') { "$($x.NearestSecretExpiry)" } elseif ("$($x.NearestCertificateExpiry)" -match '^\d') { "$($x.NearestCertificateExpiry)" } else { '' } }
            $expCell = if ("$($x.CredentialExpired)" -eq 'Yes') { @{ T = 'Expired'; C = $AC.Bad; B = $true } } elseif ("$($x.CredentialExpiresWithin30Days)" -eq 'Yes') { @{ T = $exp; C = $AC.WarnText; B = $true } } else { $exp }
            $owned = "$($x.OwnerInfo)" -notmatch 'Missing|^None$|^$'
            $rows.Add(@(@{ T = "$($x.AppName)"; B = $true }, $aud, $(if ($cr) { $cr -join ', ' } else { '—' }), $expCell, (& $ownCell $owned), ("$($x.ApiPermissionNames)" -replace '\s*;\s*', ', ')))
        }
        $y = Add-AdTable $sb $x0 $y $cols $rows 26 11 -FilterGroup 'app' -RowKeys $keys
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'AppRegEnterpriseApps' -MapLabel 'App registrations' -FileName 'Entra ID - App registrations' -RemovePattern '*App registrations*.svg' -SourceFolder $SourceFolder
}
