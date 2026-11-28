# Autodoc v1.0
function Build-DomainMapSvg {
    <#
        Domains: type, default domain and the users signing in with the domain.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $d = $f.Domains
    if (-not $d) { Write-Host "No domain data in this export." -ForegroundColor Yellow; return }
    $AC = $script:AdC; $n = { param($v) Format-AdNum $v }

    $sub = "$($d.Total) domains · $($d.Managed) managed · $($d.Federated) federated · $($d.NoType) without type"
    $m = New-AdMap -Facts $f -Area 'Domains' -Sub $sub
    $sb = $m.Sb; $x0 = $m.X; $y = $m.Y

    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($x in $d.Domains) {
        $name = if ($x.Default) { "$($x.Name)  (default)" } else { $x.Name }
        $type = switch ($x.Type) { 'Federated' { @{ T = 'Federated'; C = '#5A3C9A'; B = $true } } 'Managed' { @{ T = 'Managed'; C = $AC.PrimaryDark; B = $true } } default { @{ T = 'None'; C = $AC.Muted } } }
        $rows.Add(@(@{ T = $name; B = $true }, $type, (& $n $x.Users)))
    }
    $cols = @(@{ H = 'Domain'; W = 824 }, @{ H = 'Type'; W = 250 }, @{ H = 'Users'; W = 230; A = 'end' })
    $y = Add-AdTable $sb $x0 $y $cols $rows 38
    $y += 28

    # fact boxes
    $notes = @()
    $noType = @($d.Domains | Where-Object Type -eq 'None')
    if ($noType.Count) { $notes += , @('Without type', "$(($noType | ForEach-Object Name) -join ', ') have no authentication type.", $AC.Neutral) }
    if ($notes.Count) {
        $w = ($m.Inner - ($notes.Count - 1) * 16) / $notes.Count; $hm = 0
        for ($i = 0; $i -lt $notes.Count; $i++) { $hm = [math]::Max($hm, (Add-AdNote $sb ($x0 + $i * ($w + 16)) $y $w $notes[$i][0] $notes[$i][1] $notes[$i][2])) }
        $y += $hm
    }

    Complete-AdMap -Map $m -Bottom $y -Source 'TenantInformationDomain' -MapLabel 'Domains' -FileName 'Entra ID - Domains' -RemovePattern '*Domains*.svg' -SourceFolder $SourceFolder
}
