# Autodoc v1.0
function Get-UserAuthenticationMethodInfo {
    <# Returns the distinct registered auth methods for a user as a joined string + count. #>
    param([string]$UserId)

    try {
        $methods = Get-MgUserAuthenticationMethod -UserId $UserId -All -ErrorAction Stop
        $methodNames = foreach ($method in $methods) {
            $odataType = $method.AdditionalProperties['@odata.type']
            Resolve-AuthenticationMethodName -ODataType $odataType
        }
        $methodNames = $methodNames | Where-Object { $_ } | Sort-Object -Unique

        return @{
            AuthenticationMethods     = $methodNames -join "; "
            AuthenticationMethodCount = $methodNames.Count
        }
    }
    catch {
        Write-AutodocGraphWarning -Kind 'authentication methods' -Target $UserId -ErrorRecord $_
        return @{
            AuthenticationMethods     = ""
            AuthenticationMethodCount = 0
        }
    }
}

function ConvertTo-AutodocAuthMethodInfo {
    <#
        The same result as Get-UserAuthenticationMethodInfo, from an answer of
        Invoke-AutodocGraphBatch (GET /users/{id}/authentication/methods).
        A failed or missing answer is reported (Write-AutodocGraphWarning) and
        gives an empty result, as before.
    #>
    param($Result, [string]$UserName)
    if ($null -eq $Result -or $Result.Error) {
        Write-AutodocGraphWarning -Kind 'authentication methods' -Target $UserName -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' })
        return @{ AuthenticationMethods = ""; AuthenticationMethodCount = 0 }
    }
    $methodNames = foreach ($method in @($Result.Value)) {
        $odataType = if ($method -is [System.Collections.IDictionary]) { $method['@odata.type'] } else { $method.'@odata.type' }
        Resolve-AuthenticationMethodName -ODataType $odataType
    }
    $methodNames = @($methodNames | Where-Object { $_ } | Sort-Object -Unique)
    @{
        AuthenticationMethods     = $methodNames -join "; "
        AuthenticationMethodCount = $methodNames.Count
    }
}
