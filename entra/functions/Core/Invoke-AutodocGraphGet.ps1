# Autodoc v1.0
function Invoke-AutodocGraphGet {
    <#
        Read-only GET against Microsoft Graph with paging.
        - -All follows @odata.nextLink and returns every item in "value".
        - Without -All the response object is returned as is (a single
          resource such as /policies/authorizationPolicy).
        - On an error (403 missing permission / licence, 404 not configured)
          nothing is thrown: $null is returned and the reason is added to
          -Errors (a list), so one missing setting never stops a collector.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Uri,
        [switch]$All,
        [System.Collections.Generic.List[object]]$Errors,
        [string]$Name
    )

    if ($Uri -notmatch '^https://') { $Uri = "https://graph.microsoft.com/$($Uri.TrimStart('/'))" }
    try {
        if (-not $All) {
            return (Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop)
        }
        $items = [System.Collections.Generic.List[object]]::new()
        $next = $Uri
        while ($next) {
            $resp = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop
            foreach ($v in @($resp.value)) { if ($null -ne $v) { $items.Add($v) } }
            $next = $resp.'@odata.nextLink'
        }
        return , $items.ToArray()
    }
    catch {
        $msg = "$($_.Exception.Message)"
        $code = if ($msg -match '\b(400|401|403|404|429|500|503)\b') { $Matches[1] } else { '' }
        $what = if ($Name) { $Name } else { $Uri }
        Write-Host "  Could not read $what$(if ($code) { " ($code)" }): $($msg.Split([char]10)[0])" -ForegroundColor DarkYellow
        if ($null -ne $Errors) { $Errors.Add([pscustomobject]@{ Setting = $what; Code = $code; Message = $msg.Split([char]10)[0] }) }
        return $null
    }
}
