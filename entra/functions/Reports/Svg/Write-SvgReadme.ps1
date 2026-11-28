# Autodoc v1.0
function Write-SvgReadme {
    <#
        Writes a README.md into the SVG output folder describing each generated
        SVG map and what it contains. Called by the SVG report step so a fresh
        description travels with every export.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$SvgFolder)

    $readme = @'
# Autodoc - SVG maps

This folder contains the SVG maps generated from the Microsoft Entra ID export
(the JSON files under `../../rawDataJson`). Each file is a self-contained
picture - open it in a web browser. Every map has the same layout: a navy
header with the tenant, the figures, and the data source in the footer.

The maps describe the current state only. Suggestions and recommendations are
in the separate Rekommendation files (`../recommendations`).

Filenames end with a timestamp (yyyy-MM-dd_HH.mm.ss) so re-runs never overwrite
earlier output. A PDF copy of every map is written to the `../pdf` folder.

## Files and what they contain

- **Dashboard** - users, MFA registration and licence use, then
  one card per area (user status, groups, Conditional Access, directory roles,
  app registrations, enterprise apps, devices, licences).
- **Hub** - the tenant in the middle and one card per area with its Azure icon,
  headline number and one fact.
- **Overview index** - every area with its largest items and the map that holds
  the detail.
- **Users (types, domains, auth, titles)** - members and guests, last
  interactive sign-in, authentication methods besides password, job titles and
  sign-in names by domain. Source: `UserInformation`, `UserSignInActivity`,
  `UserRegistrationDetails`.
- **Licenses (SKUs)** - purchased products by utilisation with the product name
  and SKU code, free units and a status (Critical = 10% or fewer free, Watch =
  11-30% free, OK = more), then free and trial products. Source:
  `LicensesInformation` and Microsoft's licensing reference CSV in the cache.
- **Organization Department Officelocation chart** - members per department
  (rows) and office (columns) as a heat map with totals. Source: `UserInformation`.
- **Groups (all)** - totals, groups without owner, empty groups, type, source,
  members per group and visibility. The full list is in the KPI workbook.
  Source: `EntraGroups`.
- **Group owners** - owners, owner coverage, the largest owners and every owner
  with the groups they own. Source: `EntraGroups`.
- **Groups x departments** - the largest groups (rows) against the departments
  (columns) as a heat map: members of the group from each department.
  Source: `GroupMembers`.
- **Conditional Access policies** - which common protections exist and in which
  state, one row per policy, then one card per policy with what it includes
  and excludes. Source: `ConditionalAccess`.
- **RBAC roles by category** - directory roles by category; one dot per
  assignment (filled = active, ring = eligible through PIM), PRIV and READ
  tags, then every assignment. Source: `RBAC`.
- **Privileged access** - the privileged roles in use and who holds them
  (user, group or app), active or eligible. Source: `RBAC`.
- **App registrations** - credential health (expired, expiring within 30 days),
  owners, audience, then every app registration. Source: `AppRegEnterpriseApps`.
- **Enterprise apps** - single sign-on, recent use, origin and access control,
  then every app with single sign-on. Source: `EnterpriseApps`.
- **Domains** - type, default domain and users per domain. Source:
  `TenantInformationDomain`.
- **Password reset (SSPR)** - who can reset, methods, administrator policy and
  registration. Source: `PasswordReset`, `UserRegistrationDetails`.
- **Service limits** - current counts against the documented Microsoft Entra
  limits (60% plan ahead, 85% act now). Source: several JSON files +
  `Config/EntraServiceLimits.json`.

'@

    if (-not (Test-Path $SvgFolder)) { New-Item -ItemType Directory -Path $SvgFolder -Force | Out-Null }
    $path = Join-Path $SvgFolder 'README.md'
    $readme | Out-File -FilePath $path -Encoding utf8
    Write-Host "  Wrote $path" -ForegroundColor DarkGray
}
