# Autodoc v1.0
function Connect-AutodocGraph {
    <#
        Signs in to Microsoft Graph before any data is downloaded (Start ›
        Microsoft Graph › Connect). Checks the modules the same way a collection
        does, then signs in and checks the connection with Connect-EntraGraph.
        A later Download data uses this sign-in instead of asking again.
        The run is logged in Entra\files\logs like the other runs.
        Throws when the modules or the sign-in fail, so the window shows the run
        as stopped with an error.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$EntraRoot,
        [Parameter(Mandatory)][hashtable]$Settings
    )

    $logFolder = Join-Path $EntraRoot 'files\logs'
    if (-not (Test-Path $logFolder)) { New-Item -Path $logFolder -ItemType Directory -Force | Out-Null }
    $logFile = Join-Path $logFolder "Connect - $(Get-Date -Format 'yyyy-MM-dd_HH.mm.ss').txt"

    Start-Transcript -Path $logFile -Force | Out-Null
    try {
        try {
            Initialize-Modules -RequiredModules $Settings.RequiredModules `
                               -TargetGraphVersion ([version]$Settings.TargetGraphVersion) -MaxGraphVersion $(if ($Settings.MaxGraphVersion) { [version]$Settings.MaxGraphVersion } else { [version]'99.0' }) -MaxGraphVersionDesktop $(if ($Settings.MaxGraphVersionDesktop) { [version]$Settings.MaxGraphVersionDesktop } else { [version]'2.33.0' })
        }
        catch {
            Write-Host "ERROR: The module check failed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red
            Write-Host "Not connected to Microsoft Graph." -ForegroundColor Red
            throw
        }
        try { Connect-EntraGraph -Scopes @(@($Settings.Scopes) | Select-Object -Unique) | Out-Null }
        catch {
            Write-Host "Not connected to Microsoft Graph." -ForegroundColor Red
            throw
        }
        Write-Host "Download data will use this sign-in. Disconnect on the Start page signs out." -ForegroundColor Green
    }
    finally {
        Write-Host "Log: $logFile" -ForegroundColor DarkGray
        Stop-Transcript | Out-Null
    }
}
