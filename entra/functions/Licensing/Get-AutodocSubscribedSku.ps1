# Autodoc v1.0
function Get-AutodocErrorDetail {
    <#
        The whole chain of messages of an error. The Graph SDK often throws
        "One or more errors occurred." and keeps the real reason (sign-in,
        permission, network) in the inner exceptions.
    #>
    param($ErrorRecord)
    if ($ErrorRecord -is [string]) { return $ErrorRecord }
    $msgs = [System.Collections.Generic.List[string]]::new()
    $ex = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    $depth = 0
    while ($ex -and $depth -lt 8) {
        if ($ex -is [System.AggregateException] -and $ex.InnerExceptions.Count -gt 1) {
            foreach ($ie in $ex.InnerExceptions) { if ($ie.Message -and -not $msgs.Contains($ie.Message)) { $msgs.Add($ie.Message) } }
        }
        if ($ex.Message -and -not $msgs.Contains($ex.Message)) { $msgs.Add($ex.Message) }
        $ex = $ex.InnerException; $depth++
    }
    ($msgs | Where-Object { $_ -ne 'One or more errors occurred.' -or $msgs.Count -eq 1 }) -join ' -> '
}

function Get-AutodocSubscribedSku {
    <#
        The subscribed SKUs of the tenant. Tries Get-MgSubscribedSku first and,
        when that fails, the same data straight from the REST endpoint
        GET /v1.0/subscribedSkus (Invoke-MgGraphRequest), so one failing SDK
        cmdlet does not stop the collection. Returns objects with the same
        property names as Get-MgSubscribedSku. Throws only when both fail.
    #>
    [CmdletBinding()]
    param()
    try { return @(Get-MgSubscribedSku -All -ErrorAction Stop) }
    catch {
        $first = Get-AutodocErrorDetail $_
        Write-Host "  Get-MgSubscribedSku failed: $first" -ForegroundColor DarkYellow
        Write-Host "  Trying the REST endpoint /v1.0/subscribedSkus instead..." -ForegroundColor DarkYellow
    }
    try {
        $resp = Invoke-MgGraphRequest -Method GET -Uri 'https://graph.microsoft.com/v1.0/subscribedSkus' -OutputType PSObject -ErrorAction Stop
        $rows = @(foreach ($s in @($resp.value)) {
                [pscustomobject]@{
                    SkuId            = "$($s.skuId)"
                    SkuPartNumber    = "$($s.skuPartNumber)"
                    ConsumedUnits    = [int]"0$($s.consumedUnits)"
                    CapabilityStatus = "$($s.capabilityStatus)"
                    AppliesTo        = "$($s.appliesTo)"
                    PrepaidUnits     = [pscustomobject]@{ Enabled = [int]"0$($s.prepaidUnits.enabled)"; Suspended = [int]"0$($s.prepaidUnits.suspended)"; Warning = [int]"0$($s.prepaidUnits.warning)" }
                    ServicePlans     = @(foreach ($p in @($s.servicePlans)) { [pscustomobject]@{ ServicePlanId = "$($p.servicePlanId)"; ServicePlanName = "$($p.servicePlanName)"; ProvisioningStatus = "$($p.provisioningStatus)"; AppliesTo = "$($p.appliesTo)" } })
                }
            })
        Write-Host "  Read $($rows.Count) SKUs through the REST endpoint." -ForegroundColor DarkGreen
        return $rows
    }
    catch {
        throw "Could not read the subscribed SKUs. Get-MgSubscribedSku: $first. REST: $(Get-AutodocErrorDetail $_)"
    }
}
