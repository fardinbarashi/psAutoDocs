# Autodoc v1.0
function ConvertTo-AutodocVersion {
    <# '7.5.4', 'v7.7.0' or '7.6.0-preview.5' -> [version] 7.5.4 / 7.7.0 / 7.6.0; $null when it is not a version. #>
    param([string]$Text)
    $t = ("$Text".Trim() -replace '^v', '' -replace '[-+].*$', '')
    $v = $null
    if ([version]::TryParse($t, [ref]$v)) { return $v }
    $null
}

function Get-AutodocPowerShellInfo {
    <#
        What the Tools page shows about PowerShell: the version this Autodoc
        session runs in, PowerShell 7 on this computer (pwsh), the latest
        stable release (-Online: the build info Microsoft publishes at
        aka.ms/pwsh-buildinfo-stable, the same source as the official install
        script) and whether winget is there to install it.
    #>
    [CmdletBinding()]
    param([switch]$Online)

    $sessionVersion = $PSVersionTable.PSVersion
    $sessionEdition = "$($PSVersionTable.PSEdition)"

    # PowerShell 7 on this computer: the pwsh on PATH (or in Program Files), asked for its version, so an
    # update made a moment ago shows up; in PowerShell 7 without pwsh on PATH, this process itself
    $pwshPath = $null; $pwshVersion = $null
    $cmd = Get-Command pwsh -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { $pwshPath = $cmd.Source }
    elseif ($env:ProgramFiles -and (Test-Path (Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe'))) { $pwshPath = Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe' }
    if ($pwshPath) {
        try {
            $out = & $pwshPath -NoProfile -NoLogo -NonInteractive -Command '$PSVersionTable.PSVersion.ToString()' 2>$null | Select-Object -Last 1
            $pwshVersion = ConvertTo-AutodocVersion "$out"
        } catch { }
    }
    if (-not $pwshVersion -and $sessionEdition -eq 'Core') {
        $pwshPath = (Get-Process -Id $PID).Path
        $pwshVersion = ConvertTo-AutodocVersion "$sessionVersion"
    }

    $latest = $null
    if ($Online) {
        try { $latest = ConvertTo-AutodocVersion "$((Invoke-RestMethod -Uri 'https://aka.ms/pwsh-buildinfo-stable' -TimeoutSec 15 -ErrorAction Stop).ReleaseTag)" } catch { }
    }
    $winget = Get-Command winget -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1

    [pscustomobject]@{
        SessionVersion = "$sessionVersion"
        SessionEdition = $sessionEdition
        PwshPath       = $pwshPath
        PwshVersion    = $pwshVersion
        Latest         = $latest
        Winget         = $(if ($winget) { $winget.Source } else { $null })
        UpdateNeeded   = [bool]((-not $pwshVersion) -or ($latest -and $pwshVersion -lt $latest))
    }
}

function Update-AutodocPowerShell {
    <#
        Installs PowerShell 7, or updates it to the latest stable release,
        with winget (Tools > PowerShell, or .\Autodoc.ps1 -Mode UpdatePowerShell).
        Uses the commands Microsoft documents for Windows:
          winget install --id Microsoft.PowerShell --source winget
          winget upgrade --id Microsoft.PowerShell --source winget
        The agreements are accepted on the command line so winget does not
        stop and wait for an answer. Windows may ask for permission (UAC).
        Windows PowerShell 5.1 itself is part of Windows and is not changed.
    #>
    [CmdletBinding()]
    param()

    Write-Host ""
    Write-Host "==================== PowerShell 7 ====================" -ForegroundColor Cyan
    $i = Get-AutodocPowerShellInfo -Online
    Write-Host "  This session : PowerShell $($i.SessionVersion) ($($i.SessionEdition))"
    Write-Host "  PowerShell 7 : $(if ($i.PwshVersion) { "$($i.PwshVersion)  ($($i.PwshPath))" } else { 'not installed' })"
    Write-Host "  Latest stable: $(if ($i.Latest) { "$($i.Latest)" } else { 'could not be read (no internet?)' })"

    if ($i.PwshVersion -and $i.Latest -and $i.PwshVersion -ge $i.Latest) {
        Write-Host "PowerShell 7 is up to date ($($i.PwshVersion))." -ForegroundColor Green
        return
    }
    if (-not $i.Winget) {
        Write-Host "winget (App Installer) is not available on this computer." -ForegroundColor Red
        Write-Host "  Install PowerShell 7 from the Microsoft Store or from https://aka.ms/powershell-release?tag=stable" -ForegroundColor Yellow
        return
    }

    $verb = if ($i.PwshVersion) { 'upgrade' } else { 'install' }
    $wingetArgs = @($verb, '--id', 'Microsoft.PowerShell', '--source', 'winget', '--accept-package-agreements', '--accept-source-agreements')
    Write-Host "  Running: winget $($wingetArgs -join ' ')" -ForegroundColor Gray
    Write-Host "  Windows may ask for permission (UAC) - that window can be behind Autodoc." -ForegroundColor Yellow

    # winget draws progress bars and spinners: keep only the lines with text
    $bar = "[$([char]0x2588)$([char]0x2592)]"
    & $i.Winget @wingetArgs 2>&1 | ForEach-Object {
        foreach ($line in ("$_" -split "`r")) {
            $l = $line.Trim()
            if (-not $l -or $l -match '^[\-\\|/]+$' -or $l -match $bar) { continue }
            Write-Host "  $l"
        }
    }
    $code = $LASTEXITCODE

    $after = Get-AutodocPowerShellInfo
    if ($after.PwshVersion -and (-not $i.PwshVersion -or $after.PwshVersion -gt $i.PwshVersion)) {
        Write-Host "PowerShell 7 is now $($after.PwshVersion)." -ForegroundColor Green
    }
    elseif ($code -eq 0) {
        Write-Host "winget finished. PowerShell 7: $(if ($after.PwshVersion) { $after.PwshVersion } else { 'not found yet - open a new window' })." -ForegroundColor Green
    }
    else {
        Write-Host "winget ended with code $code - PowerShell 7 was not changed. See the lines above." -ForegroundColor Red
    }
    if ($i.SessionEdition -eq 'Desktop') {
        Write-Host "Autodoc runs in Windows PowerShell 5.1 now. Start it in PowerShell 7 to use it: in VS Code, PowerShell: Show Session Menu > PowerShell 7." -ForegroundColor Yellow
    }
}
