# Autodoc v1.0
function Write-AutodocGraphWarning {
    <#
        A Graph read for one object failed (for example the owners of one group).
        The first failure of each kind is written with its reason; the rest of
        that kind are counted, so a missing permission does not write one line
        per object. Write-AutodocGraphWarningSummary writes the counts.
    #>
    param(
        [Parameter(Mandatory)][string]$Kind,
        [string]$Target,
        $ErrorRecord
    )
    if (-not $script:AutodocGraphWarnings) { $script:AutodocGraphWarnings = [ordered]@{} }
    if ($script:AutodocGraphWarnings.Contains($Kind)) { $script:AutodocGraphWarnings[$Kind]++; return }
    $script:AutodocGraphWarnings[$Kind] = 1
    Write-Host "  WARNING: Could not read $Kind$(if ($Target) { " ($Target)" }): $(Get-AutodocErrorDetail $ErrorRecord)" -ForegroundColor Yellow
    Write-Host "  More failures of this kind are counted and shown at the end of the section." -ForegroundColor DarkYellow
}

function Write-AutodocGraphWarningSummary {
    <# Writes how many reads of each kind failed since the last summary, then starts over. #>
    if ($script:AutodocGraphWarnings -and $script:AutodocGraphWarnings.Count) {
        foreach ($k in @($script:AutodocGraphWarnings.Keys)) {
            Write-Host "  WARNING: $k could not be read for $($script:AutodocGraphWarnings[$k]) object(s) - those fields are empty." -ForegroundColor Yellow
        }
    }
    $script:AutodocGraphWarnings = [ordered]@{}
}
