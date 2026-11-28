# Autodoc v1.0
function Build-EntraExcelReport {
    <#
        STEP 2 - Builds "KPI <date>_<time>.xlsx": a dashboard and one sheet per
        area, every list as an Excel table (filters, total rows), data bars and
        status colours instead of charts, and a link back to the dashboard on
        every sheet. Facts only - recommendations are in the separate
        Rekommendation workbook.

        Sheets:
          Dashboard                headline figures, licence utilisation, identity and access, contents
          01 Licences              purchased products: purchased, assigned, free, utilisation, status
          02 Licences per user     users by number of licences, users per licence, licensed users
          03 Per department        users per licence (top 5) and department
          04 Per office            users and licences per office location
          05 Groups                every group as one table
          06 Conditional Access    one row per policy, detail columns grouped
          07 App registrations     one column per risk flag
          08 Enterprise apps       every service principal
          09 RBAC                  every role assignment, assignments per role
          10 Limits                Microsoft Entra service limits

        Reads the JSON (CSV fallback) from the most recent export folder unless
        -SourceFolder is given. No Graph connection needed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$ExportsRoot,
        [string]$SourceFolder,
        [int]$TopLicenses = 5
    )

    try { Import-Module ImportExcel -ErrorAction Stop }
    catch { Write-Host "ImportExcel is required for reports: $($_.Exception.Message)" -ForegroundColor Red; return }

    if (-not $SourceFolder) {
        if (-not (Test-Path $ExportsRoot)) { Write-Host "No exports found at $ExportsRoot - run a collection first." -ForegroundColor Yellow; return }
        $SourceFolder = (Get-ChildItem -Path $ExportsRoot -Directory | Sort-Object Name -Descending | Select-Object -First 1).FullName
    }
    if (-not $SourceFolder -or -not (Test-Path $SourceFolder)) { Write-Host "No export folder to build a report from." -ForegroundColor Yellow; return }
    Write-Host "Building KPI workbook from: $SourceFolder" -ForegroundColor Cyan

    $kpiDir = Join-Path $SourceFolder 'Report\excelkpi'
    if (-not (Test-Path $kpiDir)) { New-Item -Path $kpiDir -ItemType Directory -Force | Out-Null }
    $reportPath = Join-Path $kpiDir ("KPI " + (Get-Date -Format 'yyyy-MM-dd_HH.mm.ss') + ".xlsx")
    if (Test-Path $reportPath) { Remove-Item $reportPath -Force }

    $f = Get-AdFacts -SourceFolder $SourceFolder
    $users = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'UserInformation')
    $groups = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'EntraGroups')
    $apps = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'AppRegEnterpriseApps')
    $eapps = @(Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'EnterpriseApps')
    if (-not $f.Licences -and -not $f.Users -and -not $f.Groups) { Write-Host "Neither licence, user nor group data found - nothing to report." -ForegroundColor Yellow; return }

    $t = $f.Tenant
    $pkg = New-Object OfficeOpenXml.ExcelPackage
    $pkg.Workbook.Properties.Title = "KPI – $($t.Name)"
    $sheetSub = { param($what) "$what · $($t.Name) · export $($t.ExportDate)" }
    $yes = { param($v) "$v".Trim() -match '^(true|yes)$' }
    $built = [System.Collections.Generic.List[object]]::new()   # sheet name + description for the contents list

    # =========================================================
    # Dashboard (filled in last, but created first so it is the first tab)
    # =========================================================
    $dash = $pkg.Workbook.Worksheets.Add('Dashboard')
    $dash.TabColor = Get-AdXlColor '#0B2545'

    # =========================================================
    # 01 Licences
    # =========================================================
    $l = $f.Licences
    if ($l) {
        $ws = $pkg.Workbook.Worksheets.Add('01 Licences')
        Add-AdXlTitle $ws '01 Licences' (& $sheetSub 'Purchased products, assigned units and free units') -Columns 7
        $rows = foreach ($p in $l.Products) { , @($p.Name, $p.Sku, [int]$p.Enabled, [int]$p.Consumed, [int]$p.Free, $null, $null) }
        $tbl = Add-AdXlTable $ws 5 1 @('Product', 'SKU', 'Purchased', 'Assigned', 'Free', 'Utilisation', 'Status') @($rows) 'tblLicences' @{ 3 = '#,##0'; 4 = '#,##0'; 5 = '#,##0'; 6 = '0%' } @(3, 4, 5) 'Total' @{ 6 = 'IFERROR(SUBTOTAL(109,tblLicences[Assigned])/SUBTOTAL(109,tblLicences[Purchased]),0)' }
        $last = 5 + @($rows).Count
        for ($r = 6; $r -le $last; $r++) {
            $ws.Cells[$r, 6].Formula = "IFERROR(D$r/C$r,0)"
            $ws.Cells[$r, 7].Formula = "IF(C$r=0,`"No units`",IF(E$r/C$r<=0.1,`"Critical`",IF(E$r/C$r<=0.3,`"Watch`",`"OK`")))"
        }
        Add-AdXlDataBar $ws "F6:F$last"
        Add-AdXlRule $ws "G6:G$last" '$G6="Critical"' '#A4262C' -Bold
        Add-AdXlRule $ws "G6:G$last" '$G6="Watch"' '#9A5A12' -Bold
        Add-AdXlRule $ws "G6:G$last" '$G6="OK"' '#1E7F4F' -Bold
        $ws.Cells['A4'].Value = 'Status: Critical = 10% or fewer units free · Watch = 11–30% free · OK = more than 30% free. Utilisation and status are formulas.'
        Set-AdXlStyle $ws.Cells['A4'] -Color '#5B6472' -Size 9
        if ($l.FreeTrial.Count) {
            $r0 = $last + 4
            Add-AdXlSection $ws "A$r0" 'Free and trial products' 'Units that cost nothing or come from a trial or self-service sign-up.'
            $fr = foreach ($p in $l.FreeTrial) { , @($p.Name, $p.Sku, [int]$p.Enabled, [int]$p.Consumed) }
            [void](Add-AdXlTable $ws ($r0 + 2) 1 @('Product', 'SKU', 'Units', 'Assigned') @($fr) 'tblFreeLicences' @{ 3 = '#,##0'; 4 = '#,##0' })
        }
        Set-AdXlWidths $ws @(40, 28, 13, 13, 13, 14, 14)
        $ws.View.FreezePanes(6, 2)
        $built.Add(@('01 Licences', 'Purchased, assigned and free units per product'))
    }

    # =========================================================
    # 02 Licences per user
    # =========================================================
    $licByUser = @{}; $holding = [ordered]@{ 'No licence' = 0; '1 licence' = 0; '2 licences' = 0; '3 licences' = 0; '4 or more' = 0 }
    $deptLic = @{}; $offUsers = @{}; $offLic = @{}; $licensed = [System.Collections.Generic.List[object]]::new()
    foreach ($u in $users) {
        $names = @("$($u.AssignedLicenses)" -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ -and $_ -ne 'None' })
        switch ($names.Count) { 0 { $holding['No licence']++ } 1 { $holding['1 licence']++ } 2 { $holding['2 licences']++ } 3 { $holding['3 licences']++ } default { $holding['4 or more']++ } }
        $isGuest = "$($u.UserType)" -eq 'Guest'
        $dept = "$($u.Department)".Trim(); if (-not $dept -or $dept -eq 'None') { $dept = '(no department)' }
        $off = "$($u.OfficeLocation)".Trim(); if (-not $off -or $off -eq 'None') { $off = '(no office)' }
        if (-not $isGuest) { $offUsers[$off] = 1 + [int]$offUsers[$off]; $offLic[$off] = $names.Count + [int]$offLic[$off] }
        foreach ($nm in $names) {
            $licByUser[$nm] = 1 + [int]$licByUser[$nm]
            if (-not $deptLic.ContainsKey($dept)) { $deptLic[$dept] = @{} }
            $deptLic[$dept][$nm] = 1 + [int]$deptLic[$dept][$nm]
        }
        if ($names.Count) {
            $licensed.Add([object[]]@("$($u.DisplayName)", "$($u.UserPrincipalName)", $names.Count, $dept, $off, (($names | ForEach-Object { Get-AdProductName $_ }) -join '; ')))
        }
    }
    if ($users.Count) {
        $ws = $pkg.Workbook.Worksheets.Add('02 Licences per user')
        Add-AdXlTitle $ws '02 Licences per user' (& $sheetSub 'How many licences each user holds, and how many users hold each licence') -Columns 9
        Add-AdXlSection $ws 'A5' 'Users by number of licences'
        $hr = foreach ($k in $holding.Keys) { , @($k, [int]$holding[$k], $null) }
        [void](Add-AdXlTable $ws 6 1 @('Licences held', 'Users', 'Share') @($hr) 'tblHolding' @{ 2 = '#,##0'; 3 = '0.0%' } @(2))
        for ($r = 7; $r -le 6 + $holding.Count; $r++) { $ws.Cells[$r, 3].Formula = "IFERROR(B$r/SUBTOTAL(109,tblHolding[Users]),0)" }
        Add-AdXlDataBar $ws ("B7:B" + (6 + $holding.Count))
        Add-AdXlSection $ws 'E5' 'Users per licence'
        $sortedLic = @($licByUser.GetEnumerator() | Sort-Object { - [int]$_.Value })
        $lr = foreach ($kv in $sortedLic) { , @((Get-AdProductName $kv.Key), $kv.Key, [int]$kv.Value, $null) }
        [void](Add-AdXlTable $ws 6 5 @('Licence', 'SKU', 'Users', 'Share') @($lr) 'tblUsersPerLicence' @{ 3 = '#,##0'; 4 = '0.0%' } @(3))
        for ($r = 7; $r -le 6 + $sortedLic.Count; $r++) { $ws.Cells[$r, 8].Formula = "IFERROR(G$r/SUBTOTAL(109,tblUsersPerLicence[Users]),0)" }
        if ($sortedLic.Count) { Add-AdXlDataBar $ws ("G7:G" + (6 + $sortedLic.Count)) }
        $r0 = 10 + [math]::Max($holding.Count, $sortedLic.Count)
        Add-AdXlSection $ws "A$r0" "Licensed users · $($licensed.Count)" 'Counted from AssignedLicenses on each user (UserInformation).'
        [void](Add-AdXlTable $ws ($r0 + 2) 1 @('User', 'UserPrincipalName', 'Licences', 'Department', 'Office', 'Licence names') $licensed 'tblLicensedUsers')
        Set-AdXlWidths $ws @(28, 34, 10, 4, 38, 26, 12, 10, 4)
        $ws.Column(4).Width = 22; $ws.Column(5).Width = 38; $ws.Column(6).Width = 60
        $built.Add(@('02 Licences per user', 'Users by number of licences, users per licence, licensed users'))
    }

    # =========================================================
    # 03 Per department
    # =========================================================
    if ($deptLic.Count -and $sortedLic.Count) {
        $ws = $pkg.Workbook.Worksheets.Add('03 Per department')
        $topSku = @($sortedLic | Select-Object -First $TopLicenses | ForEach-Object { $_.Key })
        Add-AdXlTitle $ws '03 Per department' (& $sheetSub "Users per licence and department · top $($topSku.Count) licences · colour scale per column") -Columns ($topSku.Count + 2)
        $hdr = @('Department') + @($topSku | ForEach-Object { Get-AdProductName $_ }) + @('Total')
        $dr = foreach ($d in @($deptLic.Keys | Sort-Object)) {
            $vals = @($topSku | ForEach-Object { [int]$deptLic[$d][$_] })
            , (@($d) + $vals + @(($vals | Measure-Object -Sum).Sum))
        }
        $sumCols = @(2..($topSku.Count + 2))
        $fmt = @{}; foreach ($i in $sumCols) { $fmt[$i] = '#,##0' }
        [void](Add-AdXlTable $ws 5 1 $hdr @($dr) 'tblPerDepartment' $fmt $sumCols)
        $last = 5 + @($dr).Count
        for ($i = 0; $i -lt $topSku.Count; $i++) {
            $colL = [OfficeOpenXml.ExcelCellAddress]::new(1, 2 + $i).Address -replace '\d', ''
            Add-AdXlColorScale $ws "${colL}6:$colL$last"
            $ws.Cells[5, (2 + $i)].AddComment($topSku[$i], 'Autodoc') | Out-Null
        }
        Set-AdXlWidths $ws (@(28) + @(@(18) * $topSku.Count) + @(12))
        $ws.View.FreezePanes(6, 2)
        $built.Add(@('03 Per department', 'Users per licence and department'))
    }

    # =========================================================
    # 04 Per office
    # =========================================================
    if ($offUsers.Count) {
        $ws = $pkg.Workbook.Worksheets.Add('04 Per office')
        Add-AdXlTitle $ws '04 Per office' (& $sheetSub 'Users and assigned licences per office location · guests are not included') -Columns 5
        $or = foreach ($kv in @($offUsers.GetEnumerator() | Sort-Object { - [int]$offLic[$_.Key] })) { , @($kv.Key, [int]$kv.Value, [int]$offLic[$kv.Key], $null, $null) }
        [void](Add-AdXlTable $ws 5 1 @('Office', 'Users', 'Licences', 'Share of licences', 'Licences per user') @($or) 'tblPerOffice' @{ 2 = '#,##0'; 3 = '#,##0'; 4 = '0.0%'; 5 = '0.00' } @(2, 3) 'Total' @{ 4 = '1'; 5 = 'IFERROR(SUBTOTAL(109,tblPerOffice[Licences])/SUBTOTAL(109,tblPerOffice[Users]),0)' })
        $last = 5 + @($or).Count
        for ($r = 6; $r -le $last; $r++) { $ws.Cells[$r, 4].Formula = "IFERROR(C$r/SUBTOTAL(109,tblPerOffice[Licences]),0)"; $ws.Cells[$r, 5].Formula = "IFERROR(C$r/B$r,0)" }
        Add-AdXlDataBar $ws "C6:C$last"
        Set-AdXlWidths $ws @(28, 12, 12, 18, 18)
        $built.Add(@('04 Per office', 'Users and licences per office location'))
    }

    # =========================================================
    # 05 Groups
    # =========================================================
    $g = $f.Groups
    if ($g) {
        $ws = $pkg.Workbook.Worksheets.Add('05 Groups')
        Add-AdXlTitle $ws '05 Groups' (& $sheetSub "All $(Format-AdNum $g.Total) groups as one table · filters on every column") -Columns 8
        Add-AdXlKpis $ws 5 1 @(
            @{ L = 'Groups'; V = $g.Total; F = '#,##0' }, @{ L = 'Security'; V = $g.Security; F = '#,##0' }, @{ L = 'Microsoft 365'; V = $g.M365; F = '#,##0' }, @{ L = 'Dynamic'; V = $g.Dynamic; F = '#,##0' },
            @{ L = 'Synced from AD'; V = $g.OnPrem; F = '#,##0' }, @{ L = 'Without owner'; V = $g.NoOwner; F = '#,##0'; C = '#A4262C'; VC = '#A4262C' }, @{ L = 'Empty'; V = $g.Empty; F = '#,##0'; C = '#A4262C'; VC = '#A4262C' }, @{ L = 'Role-assignable'; V = $g.RoleAssignable; F = '#,##0' }) -Span 1
        # departments per group from GroupMembers
        $gDept = @{}
        foreach ($mbr in (Get-AutodocExportData -ExportFolder $SourceFolder -BaseName 'GroupMembers')) {
            $d = "$($mbr.Department)".Trim(); if (-not $d -or $d -eq 'None') { continue }
            $id = "$($mbr.GroupId)"
            if (-not $gDept.ContainsKey($id)) { $gDept[$id] = @{} }
            $gDept[$id][$d] = 1 + [int]$gDept[$id][$d]
        }
        $gr = foreach ($x in ($groups | Sort-Object DisplayName)) {
            $type = switch ("$($x.GroupCategory)") { 'M365' { 'Microsoft 365' } '' { 'Other' } default { "$($x.GroupCategory)" } }
            $mc = 0; [void][int]::TryParse("$($x.MemberCount)", [ref]$mc)
            $dp = ''
            if ($gDept.ContainsKey("$($x.Id)")) {
                $ds = @($gDept["$($x.Id)"].GetEnumerator() | Sort-Object { - $_.Value } | ForEach-Object Key)
                $dp = (($ds | Select-Object -First 4) -join '; ') + $(if ($ds.Count -gt 4) { " (+$($ds.Count - 4))" } else { '' })
            }
            $vis = "$($x.Visibility)"; if ($vis -eq 'None') { $vis = '' }
            $own = "$($x.Owners)".Trim(); if ($own -eq 'None') { $own = '' }
            , @("$($x.DisplayName)", $type, $mc, $dp, $(if ("$($x.Source)" -match 'Cloud') { 'Cloud' } else { 'Synced from AD' }), $vis, $(if ($own) { $own } else { 'No owner' }), $(if (& $yes $x.IsAssignableToRole) { 'Yes' } else { '' }), "$($x.Description)")
        }
        [void](Add-AdXlTable $ws 9 1 @('Group', 'Type', 'Members', 'Departments', 'Source', 'Visibility', 'Owner', 'Role-assignable', 'Description') @($gr) 'tblGroups' @{ 3 = '#,##0' })
        $last = 9 + @($gr).Count
        Add-AdXlRule $ws "G10:G$last" '$G10="No owner"' '#A4262C' -Bold
        Add-AdXlRule $ws "C10:C$last" '$C10=0' '#A4262C' -Bold
        Set-AdXlWidths $ws @(36, 16, 11, 40, 16, 16, 44, 15, 50)
        $ws.View.FreezePanes(10, 2)
        $built.Add(@('05 Groups', 'Every group: type, members, departments, source, owner'))
    }

    # =========================================================
    # 06 Conditional Access
    # =========================================================
    $ca = $f.CA
    if ($ca) {
        $ws = $pkg.Workbook.Worksheets.Add('06 Conditional Access')
        Add-AdXlTitle $ws '06 Conditional Access' (& $sheetSub 'One row per policy · the detail columns are grouped and open with +') -Columns 7
        Add-AdXlKpis $ws 5 1 @(@{ L = 'Policies'; V = $ca.Total }, @{ L = 'Enabled'; V = $ca.Enabled; C = '#1E7F4F' }, @{ L = 'Report-only'; V = $ca.ReportOnly; C = '#D9822B' }, @{ L = 'Disabled'; V = $ca.Disabled; C = '#9AA5B1' }) -Span 1
        $v = { param($a, $b) $x = "$b".Trim(); if (-not $x -or $x -eq 'None') { $x = "$a".Trim() }; if ($x -eq 'None') { '' } else { $x } }
        $cr = foreach ($p in $ca.Policies) {
            $r = $p.Raw
            $mfa = if ("$($r.BuiltInControls)" -match 'multifactor' -or ("$($r.AuthenticationStrengthId)" -and "$($r.AuthenticationStrengthId)" -ne 'None')) { 'Yes' } else { 'No' }
            , @($p.Name, $p.State, $p.Users, $p.Apps, $p.Conditions, $p.Grant, $mfa,
                (& $v $r.IncludeUsersRaw $r.IncludeUsersResolved), (& $v $r.ExcludeUsersRaw $r.ExcludeUsersResolved),
                (& $v $r.IncludeGroupsRaw $r.IncludeGroupsResolved), (& $v $r.ExcludeGroupsRaw $r.ExcludeGroupsResolved),
                (& $v $r.IncludeRolesRaw $r.IncludeRolesResolved), (& $v $r.ExcludeRolesRaw $r.ExcludeRolesResolved),
                (& $v $r.IncludeLocationsRaw $r.IncludeLocationsResolved), (& $v $r.ExcludeLocationsRaw $r.ExcludeLocationsResolved), "$($r.ClientAppTypes)")
        }
        [void](Add-AdXlTable $ws 9 1 @('Policy', 'State', 'Users', 'Cloud apps', 'Conditions', 'Grant / session', 'MFA', 'Include users', 'Exclude users', 'Include groups', 'Exclude groups', 'Include roles', 'Exclude roles', 'Include locations', 'Exclude locations', 'Client apps') @($cr) 'tblConditionalAccess')
        $last = 9 + @($cr).Count
        Add-AdXlRule $ws "B10:B$last" '$B10="Enabled"' '#1E7F4F' -Bold
        Add-AdXlRule $ws "B10:B$last" '$B10="Report-only"' '#9A5A12' -Bold
        Add-AdXlRule $ws "B10:B$last" '$B10="Disabled"' '#5B6472' -Bold
        Set-AdXlWidths $ws @(42, 14, 22, 26, 34, 34, 8, 30, 30, 30, 30, 30, 30, 26, 26, 22)
        for ($i = 8; $i -le 16; $i++) { $ws.Column($i).OutlineLevel = 1 }
        $ws.View.FreezePanes(10, 2)
        $built.Add(@('06 Conditional Access', 'One row per policy with included and excluded users, groups, roles and locations'))
    }

    # =========================================================
    # 07 App registrations
    # =========================================================
    if ($apps.Count) {
        $a = $f.Apps
        $ws = $pkg.Workbook.Worksheets.Add('07 App registrations')
        Add-AdXlTitle $ws '07 App registrations' (& $sheetSub 'One column per risk flag, so each can be filtered and counted') -Columns 12
        Add-AdXlKpis $ws 5 1 @(
            @{ L = 'App registrations'; V = $a.Total; F = '#,##0' }, @{ L = 'Multi-tenant'; V = $a.MultiTenant; F = '#,##0' }, @{ L = 'Without owner'; V = $a.NoOwner; F = '#,##0'; C = '#A4262C'; VC = '#A4262C' },
            @{ L = 'Expired credential'; V = $a.Expired.Count; F = '#,##0'; C = '#A4262C'; VC = '#A4262C' }, @{ L = 'Expires ≤ 30 days'; V = $a.ExpiresSoon.Count; F = '#,##0'; C = '#D9822B'; VC = '#9A5A12' }, @{ L = 'Marked high risk'; V = $a.HighRisk; F = '#,##0'; C = '#A4262C' }) -Span 2
        $flag = { param($b) if ($b) { 'Yes' } else { '' } }
        $ar = foreach ($x in ($apps | Sort-Object AppName)) {
            $owned = "$($x.OwnerInfo)" -notmatch 'Missing|^None$|^$'
            $graph = & $yes $x.UsesGraphPermissions
            $cred = (& $yes $x.HasSecrets) -or (& $yes $x.HasCertificates)
            $unused = $cred -and ("$($x.UsedWithin30Days)" -notmatch '^Yes')
            $risk = try { Get-AppRiskFinding -App $x } catch { @{ Risk = ''; Reason = '' } }
            $flags = @((-not $owned), ((-not $owned) -and $graph), $unused, (& $yes $x.CredentialExpired), (& $yes $x.CredentialExpiresWithin30Days), (& $yes $x.PublicClient), ("$($x.SignInAudience)" -ne 'AzureADMyOrg'))
            $n = @($flags | Where-Object { $_ }).Count
            , (@("$($x.AppName)", $(if ($owned) { 'Yes' } else { 'None' })) + @($flags | ForEach-Object { & $flag $_ }) + @($n, "$($risk.Risk)", "$($risk.Reason)", "$($x.AppId)"))
        }
        $hdr = @('App', 'Owner', 'No owner', 'No owner + Graph', 'No sign-in 30 d, has credentials', 'Expired credential', 'Expires ≤ 30 days', 'Public client', 'Multi-tenant', 'Flags', 'Risk', 'Reason', 'AppId')
        $tbl = Add-AdXlTable $ws 9 1 $hdr @($ar) 'tblAppRegistrations' @{} @() 'Count'
        $tbl.ShowTotal = $true; $tbl.Columns[0].TotalsRowLabel = 'Count'
        for ($i = 2; $i -le 8; $i++) { $tbl.Columns[$i].TotalsRowFunction = [OfficeOpenXml.Table.RowFunctions]::Count }
        $last = 9 + @($ar).Count
        Set-AdXlStyle $ws.Cells[($last + 1), 1, ($last + 1), 13] -Bold -Fill '#E9EDF2'
        Set-AdXlStyle $ws.Cells[10, 3, $last, 9] -HAlign Center
        Add-AdXlRule $ws "B10:B$last" '$B10="None"' '#A4262C' -Bold
        Add-AdXlRule $ws "J10:J$last" '$J10>=3' '#A4262C' -Bold
        Add-AdXlRule $ws "K10:K$last" '$K10="High"' '#FFFFFF' '#A4262C' -Bold
        Add-AdXlRule $ws "K10:K$last" '$K10="Medium"' '#7A4A0E' '#F7E1C8' -Bold
        Add-AdXlRule $ws "C10:I$last" 'C10="Yes"' '#7A1B21' '#FDE7E9'
        Set-AdXlWidths $ws @(34, 9, 11, 14, 18, 14, 14, 11, 12, 8, 10, 60, 38)
        $ws.Row(9).Height = 32; $ws.Cells[9, 1, 9, 13].Style.WrapText = $true
        $ws.View.FreezePanes(10, 2)
        $built.Add(@('07 App registrations', 'Every app registration with one column per risk flag'))
    }

    # =========================================================
    # 08 Enterprise apps
    # =========================================================
    if ($eapps.Count) {
        $e = $f.EntApps
        $ws = $pkg.Workbook.Worksheets.Add('08 Enterprise apps')
        Add-AdXlTitle $ws '08 Enterprise apps' (& $sheetSub "All $(Format-AdNum $e.Total) service principals · apps with single sign-on first") -Columns 9
        Add-AdXlKpis $ws 5 1 @(
            @{ L = 'Enterprise apps'; V = $e.Total; F = '#,##0' }, @{ L = 'Single sign-on'; V = $e.Sso; F = '#,##0' }, @{ L = 'Used, last 30 days'; V = $e.Used30; F = '#,##0' },
            @{ L = 'Assignment required'; V = $e.AssignmentRequired; F = '#,##0' }, @{ L = 'Disabled'; V = $e.Disabled; F = '#,##0'; C = '#D9822B' }, @{ L = 'Without owner'; V = $e.NoOwner; F = '#,##0'; C = '#A4262C'; VC = '#A4262C' }) -Span 1
        $er = foreach ($x in ($eapps | Sort-Object @{ e = { -not (& $yes $_.SSOConfigured) } }, AppName)) {
            $sso = if (& $yes $x.SSOConfigured) { "$($x.SSOType)" } else { 'None' }
            $last = "$($x.LastSignInDateTime)"; if ($last -match '^None') { $last = '' }
            , @("$($x.AppName)", $sso, $(if (& $yes $x.HasAppRegistration) { 'This tenant' } else { 'Microsoft or external' }), $(if (& $yes $x.AppRoleAssignmentRequired) { 'Yes' } else { 'No' }),
                $(if (& $yes $x.AccountEnabled) { 'Yes' } else { 'No' }), $(if ("$($x.UsedWithin30Days)" -match '^Yes') { 'Yes' } else { 'No' }),
                $(if ("$($x.OwnerInfo)" -match 'Missing|^None$|^$') { 'None' } else { 'Yes' }), $last, "$($x.AppId)")
        }
        [void](Add-AdXlTable $ws 9 1 @('App', 'SSO type', 'Origin', 'Assignment required', 'Enabled', 'Used 30 d', 'Owner', 'Last sign-in', 'AppId') @($er) 'tblEnterpriseApps')
        $last = 9 + @($er).Count
        Add-AdXlRule $ws "B10:B$last" '$B10="Password"' '#9A5A12' -Bold
        Add-AdXlRule $ws "G10:G$last" '$G10="None"' '#A4262C' -Bold
        Add-AdXlRule $ws "E10:E$last" '$E10="No"' '#5B6472'
        Set-AdXlWidths $ws @(36, 14, 22, 12, 10, 10, 10, 20, 38)
        $ws.View.FreezePanes(10, 2)
        $built.Add(@('08 Enterprise apps', 'Every service principal: single sign-on, origin, use, owner'))
    }

    # =========================================================
    # 09 RBAC
    # =========================================================
    $rb = $f.Rbac
    if ($rb) {
        $ws = $pkg.Workbook.Worksheets.Add('09 RBAC')
        Add-AdXlTitle $ws '09 RBAC' (& $sheetSub "All $($rb.Total) role assignments in one table") -Columns 9
        Add-AdXlKpis $ws 5 1 @(
            @{ L = 'Roles in use'; V = $rb.Roles.Count }, @{ L = 'Assignments'; V = $rb.Total }, @{ L = 'Privileged'; V = $rb.Privileged.Count; C = '#A4262C' },
            @{ L = 'Eligible (PIM)'; V = $rb.Eligible; C = '#1E7F4F' }, @{ L = 'To groups'; V = @($rb.Assignments | Where-Object Type -eq 'Group').Count; C = '#D9822B' }, @{ L = 'To apps'; V = @($rb.Assignments | Where-Object Type -eq 'ServicePrincipal').Count; C = '#D9822B' }) -Span 1
        $typeName = @{ User = 'User'; Group = 'Group'; ServicePrincipal = 'App' }
        $rr = foreach ($x in ($rb.Assignments | Sort-Object @{ e = { -not $_.Privileged } }, Role, Principal)) {
            $tn = $typeName["$($x.Type)"]; if (-not $tn) { $tn = "$($x.Type)" }
            , @($x.Role, $x.Principal, $tn, $(if ($x.Eligible) { 'Eligible (PIM)' } else { 'Active' }), $(if ($x.Privileged) { 'Yes' } else { '' }))
        }
        [void](Add-AdXlTable $ws 9 1 @('Role', 'Principal', 'Type', 'Assignment', 'Privileged') @($rr) 'tblRbac')
        $last = 9 + @($rr).Count
        Add-AdXlRule $ws "E10:E$last" '$E10="Yes"' '#A4262C' -Bold
        Add-AdXlRule $ws "D10:D$last" '$D10="Eligible (PIM)"' '#1E7F4F' -Bold
        Add-AdXlSection $ws 'G8' 'Assignments per role'
        $pr = foreach ($ro in $rb.Roles) { , @($ro.Role, [int]($ro.Active + $ro.Eligible), [int]$ro.Eligible) }
        [void](Add-AdXlTable $ws 9 7 @('Role', 'Assignments', 'Eligible') @($pr) 'tblRbacPerRole' @{} @(2, 3))
        Add-AdXlDataBar $ws ("H10:H" + (9 + @($pr).Count))
        Set-AdXlWidths $ws @(38, 34, 9, 16, 11, 4, 38, 13, 10)
        $ws.View.FreezePanes(10, 1)
        $built.Add(@('09 RBAC', 'Every role assignment, privileged roles first'))
    }

    # =========================================================
    # 10 Limits
    # =========================================================
    $lim = @($f.Limits | Sort-Object { - [double]$_.PercentUsed })
    if ($lim.Count) {
        $ws = $pkg.Workbook.Worksheets.Add('10 Limits')
        Add-AdXlTitle $ws '10 Limits' (& $sheetSub 'Microsoft Entra service limits against this export · limits from Microsoft Learn via Config\EntraServiceLimits.json') -Columns 8
        $top = [double]$lim[0].PercentUsed
        Add-AdXlKpis $ws 5 1 @(
            @{ L = 'Limits tracked'; V = $lim.Count }, @{ L = 'Highest usage'; V = $top / 100; F = '0.0%' },
            @{ L = 'At 60% or more'; V = @($lim | Where-Object { [double]$_.PercentUsed -ge 60 }).Count; C = '#D9822B' }, @{ L = 'At 85% or more'; V = @($lim | Where-Object { [double]$_.PercentUsed -ge 85 }).Count; C = '#A4262C' }) -Span 1
        $lr = foreach ($x in $lim) {
            $p = [double]$x.PercentUsed
            $st = if ($p -gt 100) { 'Over the limit' } elseif ($p -ge 85) { 'Act now' } elseif ($p -ge 60) { 'Plan ahead' } else { 'OK' }
            , @("$($x.Area)", "$($x.Label)", [double]$x.Current, [double]$x.Limit, ($p / 100), $st, "$($x.Type)", "$($x.Note)")
        }
        [void](Add-AdXlTable $ws 9 1 @('Area', 'Limit', 'Current', 'Limit value', '% used', 'Status', 'Type', 'Note') @($lr) 'tblLimits' @{ 3 = '#,##0'; 4 = '#,##0'; 5 = '0.0%' })
        $last = 9 + @($lr).Count
        Add-AdXlDataBar $ws "E10:E$last"
        Add-AdXlRule $ws "F10:F$last" '$F10="OK"' '#1E7F4F' -Bold
        Add-AdXlRule $ws "F10:F$last" '$F10="Plan ahead"' '#9A5A12' -Bold
        Add-AdXlRule $ws "F10:F$last" 'OR($F10="Act now",$F10="Over the limit")' '#A4262C' -Bold
        $ws.Cells["A$($last + 2)"].Value = 'Thresholds as in the SVG map: 60% plan ahead, 85% act now. Source: Microsoft Entra service limits and restrictions (learn.microsoft.com).'
        Set-AdXlStyle $ws.Cells["A$($last + 2)"] -Color '#5B6472' -Size 9
        Set-AdXlWidths $ws @(20, 34, 12, 12, 12, 14, 30, 80)
        $built.Add(@('10 Limits', 'Microsoft Entra service limits'))
    }

    # =========================================================
    # Dashboard
    # =========================================================
    $ws = $dash
    Add-AdXlTitle $ws "KPI – $($t.Name)" "Microsoft Entra ID · tenant $($t.Id)" '' -Columns 12
    $ws.Cells['A3'].Value = "Export $($t.ExportDate) · Generated $($t.Date) · $($t.Env)"
    Set-AdXlStyle $ws.Cells['A3'] -Color '#5B6472' -Size 10
    $u = $f.Users
    $kp = @()
    if ($u) { $kp += @{ L = 'Users'; V = $u.Total; F = '#,##0'; S = "$(Format-AdNum $u.Members) members"; Span = 1 }; $kp += @{ L = 'Guests'; V = $u.Guests; F = '#,##0'; S = "$(Format-AdPct $u.Guests $u.Total) of users" } }
    if ($t.Devices) { $kp += @{ L = 'Devices'; V = $t.Devices; F = '#,##0'; S = $(if ($f.Intune) { "$(Format-AdNum $f.Intune.Managed) in Intune" } else { '' }) } }
    if ($g) { $kp += @{ L = 'Groups'; V = $g.Total; F = '#,##0'; S = "$(Format-AdNum $g.M365) Microsoft 365" } }
    if ($f.Apps) { $kp += @{ L = 'App registrations'; V = $f.Apps.Total; F = '#,##0'; S = "$(Format-AdNum $f.Apps.HighRisk) marked high risk" } }
    if ($l -and $l.Units) { $kp += @{ L = 'Licence units used'; V = $l.Used / $l.Units; F = '0%'; S = "$(Format-AdNum $l.Used) of $(Format-AdNum $l.Units)" } }
    Add-AdXlKpis $ws 5 1 $kp -Span 2

    $r0 = 10
    if ($l) {
        Add-AdXlSection $ws "A$r0" 'Licence utilisation by product' '% of purchased units · sorted'
        $lu = foreach ($p in $l.Products) { , @($p.Name, $(if ($p.Enabled) { $p.Consumed / $p.Enabled } else { 0 }), [int]$p.Consumed, [int]$p.Enabled) }
        [void](Add-AdXlTable $ws ($r0 + 2) 1 @('Product', 'Used', 'Assigned', 'Purchased') @($lu) 'tblDashLicences' @{ 2 = '0%'; 3 = '#,##0'; 4 = '#,##0' })
        $lastL = $r0 + 2 + @($lu).Count
        Add-AdXlDataBar $ws ("B$($r0 + 3):B$lastL")
        Add-AdXlRule $ws ("A$($r0 + 3):A$lastL") '$B13>=0.9' '#A4262C' -Bold
    }
    # identity and access
    $ia = [System.Collections.Generic.List[object]]::new()
    if ($u) { $ia.Add(@('Enabled users', (Format-AdNum $u.Enabled))) }
    if ($u -and $u.HasRegistration -and $u.Members) { $ia.Add(@('MFA registered (members)', (Format-AdPct $u.Mfa $u.Members))) }
    if ($ca) { $ia.Add(@('Conditional Access policies enabled', "$($ca.Enabled) of $($ca.Total)")) }
    if ($rb) { $ia.Add(@('Role assignments through PIM', "$($rb.Eligible) of $($rb.Total)")) }
    if ($f.EntApps) { $ia.Add(@('Enterprise apps with single sign-on', "$($f.EntApps.Sso) of $($f.EntApps.Total)")) }
    Add-AdXlSection $ws "G$r0" 'Identity and access'
    $rr = $r0 + 2
    foreach ($x in $ia) {
        $ws.Cells[$rr, 7].Value = $x[0]; $ws.Cells[$rr, 10].Value = $x[1]
        Set-AdXlStyle $ws.Cells[$rr, 10] -Bold -HAlign Right
        $b = $ws.Cells[$rr, 7, $rr, 10].Style.Border.Bottom; $b.Style = [OfficeOpenXml.Style.ExcelBorderStyle]::Thin; $b.Color.SetColor((Get-AdXlColor '#E1E6EC'))
        $rr++
    }
    $rr += 2
    Add-AdXlSection $ws "G$rr" 'Contents'
    $rr += 1
    foreach ($s in $built) {
        Set-AdXlLink -Ws $ws -Address "G$rr" -Sheet $s[0] -Text "$($s[0]) →"
        $ws.Cells[$rr, 9].Value = $s[1]
        Set-AdXlStyle $ws.Cells[$rr, 9] -Color '#5B6472' -Size 9
        $rr++
    }
    Set-AdXlWidths $ws @(38, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14, 14)

    try { $pkg.SaveAs([System.IO.FileInfo]::new($reportPath)) }
    finally { $pkg.Dispose() }

    Write-Host ""
    Write-Host "Done. KPI workbook created:" -ForegroundColor Green
    Write-Host $reportPath -ForegroundColor Green
    return $reportPath
}
