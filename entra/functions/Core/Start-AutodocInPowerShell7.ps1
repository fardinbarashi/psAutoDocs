# Autodoc v1.0
function Find-AutodocPwsh {
    <# The path of pwsh (PowerShell 7) on this computer, or $null. #>
    $cmd = Get-Command pwsh -CommandType Application -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($cmd) { return $cmd.Source }
    if ($env:ProgramFiles) {
        $p = Join-Path $env:ProgramFiles 'PowerShell\7\pwsh.exe'
        if (Test-Path $p) { return $p }
    }
    $null
}

function ConvertTo-AutodocArgumentText {
    <#
        Rebuilds the parameters Autodoc.ps1 was started with as PowerShell
        source text (switches, strings and string arrays), so the same run can
        be started again in PowerShell 7. pwsh -File cannot pass arrays
        (-Collectors a,b), so the restart uses -EncodedCommand with this text.
    #>
    param([hashtable]$BoundParameters)
    $q = { param($v) "'" + ("$v" -replace "'", "''") + "'" }
    $parts = foreach ($k in @($BoundParameters.Keys | Sort-Object)) {
        $v = $BoundParameters[$k]
        if ($v -is [System.Management.Automation.SwitchParameter] -or $v -is [bool]) { if ([bool]$v) { "-$k" } }
        elseif ($v -is [array]) { if (@($v).Count) { "-$k " + ((@($v) | ForEach-Object { & $q $_ }) -join ',') } }
        elseif ($null -ne $v) { "-$k " + (& $q $v) }
    }
    ($parts | Where-Object { $_ }) -join ' '
}

function Start-AutodocInPowerShell7 {
    <#
        Autodoc runs in PowerShell 7. Started in Windows PowerShell 5.1
        (powershell.exe, the ISE, or VS Code with Windows PowerShell selected),
        it starts itself again in pwsh with the same parameters and returns
        $true - the caller then stops. Microsoft Graph 2.34 and later do not
        work in Windows PowerShell 5.1.
        - In a console (also the VS Code terminal) pwsh runs in the same
          window and Autodoc waits for it.
        - In the ISE, which has no console, pwsh opens in a new window.
        - PowerShell 7 missing: asks once whether to install it with winget,
          then starts it. Declined or failed: returns $false and Autodoc
          continues in Windows PowerShell 5.1 (Graph 2.33.0).
        -Edition is for tests; normally the edition of this session.
    #>
    param(
        [Parameter(Mandatory)][string]$ScriptPath,
        [hashtable]$BoundParameters = @{},
        [string]$Edition = "$($PSVersionTable.PSEdition)",
        [string]$HostName = "$($Host.Name)"
    )
    if ($Edition -ne 'Desktop') { return $false }

    Write-Host "Autodoc was started in Windows PowerShell $($PSVersionTable.PSVersion) - it runs in PowerShell 7." -ForegroundColor Yellow
    $pwsh = Find-AutodocPwsh
    if (-not $pwsh) {
        Write-Host "PowerShell 7 is not installed on this computer." -ForegroundColor Yellow
        $a = Read-AutodocAnswer -Prompt 'Install PowerShell 7 now with winget? (Y/N)'
        if ($a -in 'Y', 'J') {
            Update-AutodocPowerShell
            $pwsh = Find-AutodocPwsh
            # a fresh install is not on PATH in this session yet
            if (-not $pwsh -and $env:LOCALAPPDATA) {
                $alias = Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\pwsh.exe'
                if (Test-Path $alias) { $pwsh = $alias }
            }
        }
        if (-not $pwsh) {
            Write-Host "Continuing in Windows PowerShell 5.1 - Microsoft Graph is limited to version 2.33.0 here." -ForegroundColor Yellow
            return $false
        }
    }

    $argText = ConvertTo-AutodocArgumentText -BoundParameters $BoundParameters
    $command = "& '$("$ScriptPath" -replace "'", "''")' $argText".Trim()
    $encoded = [Convert]::ToBase64String([System.Text.Encoding]::Unicode.GetBytes($command))
    Write-Host "Starting Autodoc in PowerShell 7: $pwsh" -ForegroundColor Cyan

    if ($HostName -eq 'Windows PowerShell ISE Host') {
        # the ISE cannot host a console program: a new window that stays open when Autodoc ends
        Start-Process -FilePath $pwsh -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-NoExit', '-EncodedCommand', $encoded) | Out-Null
        Write-Host "Autodoc opened in a new PowerShell 7 window." -ForegroundColor Cyan
    }
    else {
        # same console, nothing redirected: questions, colours and the window work as in a normal start
        Start-Process -FilePath $pwsh -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-EncodedCommand', $encoded) -NoNewWindow -Wait | Out-Null
        Write-Host "Autodoc (PowerShell 7) has ended." -ForegroundColor DarkGray
    }
    $true
}
