# Autodoc v1.0
function Build-EntraSvgMaps {
    <#
        Builds every SVG map for an export into <export>\Report\svg and returns
        that folder. Shared by the SVG report and the HTML report so the list of
        maps lives in one place.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder
    )

    # remove any earlier set of maps first, so running SVG + HTML (+ Word) together,
    # or re-running, leaves a single current set instead of duplicates
    $svgDir = Join-Path $SourceFolder 'Report\svg'
    if (Test-Path $svgDir) { Get-ChildItem -Path $svgDir -Filter '*.svg' -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue }

    Build-KpiDashboardSvg         -SourceFolder $SourceFolder | Out-Null   # dashboard (headline figures + area cards)
    Build-OverviewMapSvg          -SourceFolder $SourceFolder -Style hub  | Out-Null   # one-page overview (hub)
    Build-OverviewMapSvg          -SourceFolder $SourceFolder -Style tree | Out-Null   # overview index
    Build-UsersMapSvg             -SourceFolder $SourceFolder | Out-Null   # users
    Build-LicenceMapSvg           -SourceFolder $SourceFolder | Out-Null   # licences
    Build-OrgMapSvg               -SourceFolder $SourceFolder | Out-Null   # department x office heat map
    Build-GroupsMapSvg            -SourceFolder $SourceFolder | Out-Null   # groups
    Build-GroupOwnerMapSvg        -SourceFolder $SourceFolder | Out-Null   # group owners
    Build-GroupDeptMapSvg         -SourceFolder $SourceFolder | Out-Null   # largest groups x departments heat map
    Build-ConditionalAccessMapSvg -SourceFolder $SourceFolder | Out-Null   # Conditional Access
    Build-RbacMapSvg              -SourceFolder $SourceFolder | Out-Null   # directory roles by category
    Build-RbacPrivilegedMapSvg    -SourceFolder $SourceFolder | Out-Null   # privileged access
    Build-AppRegMapSvg            -SourceFolder $SourceFolder | Out-Null   # app registrations
    Build-EnterpriseAppMapSvg     -SourceFolder $SourceFolder | Out-Null   # enterprise apps
    Build-DomainMapSvg            -SourceFolder $SourceFolder | Out-Null   # domains (+ mail records)
    Build-PasswordResetMapSvg     -SourceFolder $SourceFolder | Out-Null   # SSPR
    Build-LimitsMapSvg            -SourceFolder $SourceFolder | Out-Null   # service limits

    # links between the maps (cards on the dashboard, hub and overview index)
    Set-AdMapLinks -SvgDir $svgDir

    return (Join-Path $SourceFolder 'Report\svg')
}
