# Autodoc v1.0
function Connect-EntraGraph {
    <#
        Connects to Microsoft Graph with the given scopes and checks that the
        connection works before anything is collected:
          1. Connect-MgGraph (the sign-in)
          2. Get-MgContext must name a tenant and an account
          3. one read of /organization must answer (needs only User.Read)
        Each step that fails writes an ERROR line with the reason and throws,
        so the caller stops and nothing is collected without a connection.
        Scopes asked for but not granted are listed as a warning: the sections
        that need them report their own errors.
        Already signed in (Connect on the Start page) with every scope: the
        sign-in is used again and only steps 2 and 3 are done.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string[]]$Scopes
    )

    # an earlier sign-in in this session (Start › Connect) is used when it has every scope;
    # Get-MgContext only once the module is loaded, so it never loads another Graph version
    $existing = $null
    if (Get-Module -Name Microsoft.Graph.Authentication) {
        try { $existing = Get-MgContext -ErrorAction Stop }
        catch { Write-Host "WARNING: Reading the current Microsoft Graph session failed - signing in again: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
    }
    $reuse = $existing -and "$($existing.TenantId)" -and "$($existing.Account)" -and
             -not @($Scopes | Where-Object { $_ -and @($existing.Scopes) -notcontains $_ }).Count

    # 1. sign-in
    try {
        if ($reuse) {
            Write-Host "Checking the Microsoft Graph sign-in: $($existing.Account) (tenant $($existing.TenantId))..." -ForegroundColor Yellow
        }
        else {
            Write-Host "Connecting to Microsoft Graph..." -ForegroundColor Yellow
            Connect-MgGraph -Scopes $Scopes -ErrorAction Stop | Out-Null
        }
    }
    catch {
        $detail = Get-AutodocErrorDetail $_
        Write-Host "ERROR: Connecting to Microsoft Graph failed: $detail" -ForegroundColor Red
        Write-Host "  Check that the sign-in window was completed (it may be behind other windows), that the account" -ForegroundColor Yellow
        Write-Host "  can sign in to this tenant, and that an administrator has consented to the Autodoc permissions." -ForegroundColor Yellow
        throw "Not connected to Microsoft Graph: $detail"
    }

    # 2. the session must name a tenant and an account
    $context = $null
    try { $context = Get-MgContext -ErrorAction Stop }
    catch { Write-Host "ERROR: Reading the Microsoft Graph session failed: $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    if ($null -eq $context -or -not "$($context.TenantId)") {
        Write-Host "ERROR: The sign-in returned no Microsoft Graph session (no tenant)." -ForegroundColor Red
        throw "Not connected to Microsoft Graph: the sign-in returned no session."
    }

    # 3. Graph must answer with this sign-in
    $tenantName = ''
    try {
        $org = Invoke-MgGraphRequest -Method GET -Uri 'v1.0/organization?$select=id,displayName' -ErrorAction Stop
        $first = @($org.value) | Select-Object -First 1
        if ($first) { $tenantName = "$($first.displayName)" }
    }
    catch {
        $detail = Get-AutodocErrorDetail $_
        Write-Host "ERROR: Signed in, but Microsoft Graph does not answer: $detail" -ForegroundColor Red
        throw "Microsoft Graph does not answer after the sign-in: $detail"
    }

    $missing = @($Scopes | Where-Object { $_ -and @($context.Scopes) -notcontains $_ } | Select-Object -Unique)
    if ($missing.Count) {
        Write-Host "WARNING: These permissions were not granted - sections that need them will report errors:" -ForegroundColor Yellow
        Write-Host "  $($missing -join ', ')" -ForegroundColor Yellow
    }

    Write-Host "Connected to Microsoft Graph. Tenant: $(if ($tenantName) { "$tenantName ($($context.TenantId))" } else { $context.TenantId }), account: $($context.Account)" -ForegroundColor DarkGreen
    Write-Host "Microsoft Graph check: OK - continuing." -ForegroundColor DarkGreen
    return $context
}
