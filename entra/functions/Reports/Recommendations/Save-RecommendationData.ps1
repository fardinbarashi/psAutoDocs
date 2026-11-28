# Autodoc v1.0
function Save-RecommendationData {
    <#
        Writes the result of Get-RecommendationData to a JSON file. This
        file is what the Word, Excel and map files are built from, so the three
        always show the same proposals and can be rebuilt later from the file
        (Build-EntraRecommendationReport -DataJson). The texts stay in
        Entra\Config\Recommendations.json and are not copied in.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Data,
        [Parameter(Mandatory)][string]$Path,
        [string]$SourceFolder
    )

    $doc = [ordered]@{
        Generated    = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        SourceFolder = $SourceFolder
        Language     = $Data.Language
        Tenant       = $Data.Tenant
        AreaOrder    = @($Data.AreaOrder)
        SevOrder     = @($Data.SevOrder)
        Improvements = @($Data.Improvements)
        ManualChecks = @($Data.ManualChecks)
    }
    $dir = Split-Path $Path -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
    ConvertTo-AutodocJsonSafe -InputObject $doc -Depth 8 | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $Path -Encoding UTF8
    return $Path
}

function Import-RecommendationData {
    <#
        Reads a JSON file written by Save-RecommendationData and returns the
        same shape as Get-RecommendationData (texts re-attached from
        Entra\Config\Recommendations.json). -Language overrides the
        language stored in the file.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Path,
        [string]$Language
    )

    $doc = Read-AutodocJson -Path $Path
    $entraRoot = Split-Path (Split-Path (Split-Path $PSScriptRoot))   # Functions\Reports\Recommendations -> Entra
    $cfg = Read-AutodocJson -Path (Join-Path $entraRoot 'Config\Recommendations.json') -AsHashtable
    $lang = if ($Language) { $(if ($Language -eq 'en') { 'en' } else { 'sv' }) } else { "$($doc.Language)" }

    # another language than the file: take the rule texts from the config again
    # (texts edited by hand in the JSON are kept when the language is the same)
    $improvements = @($doc.Improvements | Where-Object { $null -ne $_ })
    if ($lang -ne "$($doc.Language)") {
        foreach ($row in $improvements) {
            $rule = $cfg.Rules["$($row.Id)"]
            if (-not $rule) { continue }
            $pick = { param($e) if ($e -and "$($e[$lang])") { "$($e[$lang])" } else { "$($e['en'])" } }
            $row.AreaName       = & $pick $cfg.Areas["$($rule.Area)"]
            $row.Title          = & $pick $rule.Title
            $row.Finding        = (& $pick $rule.Finding) -f $row.Count, "$($row.Extra)"
            $row.Recommendation = & $pick $rule.Recommendation
        }
    }

    [pscustomobject]@{
        Language     = $lang
        Config       = $cfg
        Tenant       = $doc.Tenant
        SourceFolder = "$($doc.SourceFolder)"
        Improvements = $improvements
        AreaOrder    = @($doc.AreaOrder)
        SevOrder     = @($doc.SevOrder)
        ManualChecks = $(if ($lang -ne "$($doc.Language)") {
                           @(foreach ($m in @($cfg.ManualChecks)) { [pscustomobject]@{ Title = "$($m.Title[$lang])"; Why = "$($m.Why[$lang])"; Where = "$($m.Where[$lang])" } })
                       } else { @($doc.ManualChecks | Where-Object { $null -ne $_ }) })
    }
}
