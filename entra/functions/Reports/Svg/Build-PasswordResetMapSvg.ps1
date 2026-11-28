# Autodoc v1.0
function Build-PasswordResetMapSvg {
    <#
        Self-service password reset: who can reset, with which methods, the
        administrator policy and how many members have registered.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $p = $f.Sspr
    if (-not $p) { Write-Host "No password reset data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }
    $u = $f.Users

    $m = New-AdMap -Facts $f -Area 'Self-service password reset' -Sub 'Who can reset, with which methods, and how many have registered'
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y; $gap = 16
    $w3 = ($m.Inner - 2 * $gap) / 3; $ph = 330

    $scope = "$($p.SsprEnabledScope)"
    $scopeText = switch -Regex ($scope) { '^All' { 'All users' } '^Selected' { 'Selected group only' } '^None|^$' { 'Off' } default { $scope } }
    $methods = @("$($p.MethodsAvailableToUsers)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $admMethods = @("$($p.AdministratorMethodsAvailable)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ })

    $panel = {
        param($x, $title, $lines, $chips)
        Add-AdCard $sb $x $y $w3 $ph
        Add-AdPanelTitle $sb ($x + 24) ($y + 36) $title
        $ly = $y + 70
        foreach ($l in $lines) {
            Add-AdText $sb ($x + 24) $ly $l[0] 13 $AC.Muted
            Add-AdText $sb ($x + $w3 - 24) $ly $l[1] 13 $(if ($l[2]) { $l[2] } else { $AC.Text }) '700' 'end' 30
            $ly += 30
        }
        $ly += 10
        Add-AdText $sb ($x + 24) $ly 'Methods available' 13 $AC.Muted '600'
        $ly += 12; $cx = $x + 24
        foreach ($c2 in $chips) {
            $w = [math]::Round($c2.Length * 12 * 0.56 + 28)
            if ($cx + $w -gt $x + $w3 - 24) { $cx = $x + 24; $ly += 36 }
            [void](Add-AdChip $sb $cx $ly $c2 $AC.BlueSoft $AC.PrimaryDark 12)
            $cx += $w + 8
        }
    }
    $sc = if ($scopeText -eq 'Off') { $AC.Bad } elseif ($scopeText -like 'Selected*') { $AC.WarnText } else { $AC.Good }
    $userLines = @(, @('Enabled for', $scopeText, $sc))
    if ($scope -match '^Selected' -and "$($p.SsprSelectedGroupId)") { $userLines += , @('Group', "$($p.SsprSelectedGroupId)", '') }
    $userLines += , @('Security questions', $(if ("$($p.SecurityQuestionsEnabled)" -eq 'True') { 'On' } else { 'Off' }), '')
    & $panel $x0 'Users' $userLines $methods

    $xm = $x0 + $w3 + $gap
    Add-AdCard $sb $xm $y $w3 $ph
    Add-AdPanelTitle $sb ($xm + 24) ($y + 36) 'Registered for SSPR'
    if ($u -and $u.HasRegistration -and $u.Members) {
        $pct = 100 * $u.Sspr / $u.Members
        Add-AdText $sb ($xm + 24) ($y + 110) (Format-AdPct $u.Sspr $u.Members) 52 (Get-AdMfaColor $pct) '700'
        Add-AdText $sb ($xm + 24) ($y + 140) "$(& $n $u.Sspr) of $(& $n $u.Members) members" 14 $AC.Muted
        Add-AdBar $sb ($xm + 24) ($y + 166) ($w3 - 48) 14 $pct (Get-AdMfaColor $pct)
        Add-AdText $sb ($xm + 24) ($y + 214) "$(& $n ($u.Members - $u.Sspr)) members have not registered." 13
    }
    else { Add-AdText $sb ($xm + 24) ($y + 80) 'Registration details were not part of this export.' 13 $AC.Muted }

    $xr = $x0 + 2 * ($w3 + $gap)
    $admLines = @(, @('Admin SSPR', $(if ("$($p.AdministratorSsprEnabled)" -eq 'True') { 'On' } else { 'Off' }), ''))
    if ("$($p.AdministratorMethodsRequired)") { $admLines += , @('Methods required', "$($p.AdministratorMethodsRequired)", '') }
    & $panel $xr 'Administrators' $admLines $admMethods
    $y += $ph

    Complete-AdMap -Map $m -Bottom $y -Source 'PasswordReset, UserRegistrationDetails' -MapLabel 'Password reset' -FileName 'Entra ID - Password reset (SSPR)' -RemovePattern '*Password reset*.svg' -SourceFolder $SourceFolder
}
