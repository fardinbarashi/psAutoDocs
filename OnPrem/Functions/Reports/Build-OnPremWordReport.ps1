function Build-OnPremWordReport {
    <#
        Builds the Word system documentation (.docx) of one on-premises area
        (-Area AD = Active Directory, Servers = Windows servers, DHCP, DNS, AD FS, IIS and
        WAP, SharePoint = SharePoint Server) from an
        on-premises export, in pure PowerShell (Office Open XML parts in a zip),
        so neither Word nor an extra module is needed.
        Chapters follow what the export holds: Active Directory, Windows
        servers, AD FS and IIS. The document only describes the environment.
        Text per language: OnPrem\Config\onPremText.json (sv / en); the shared
        cover labels come from Entra\Config\wordText.json and the profile
        (customer, author, document id) from Entra\Config\WordReportProfile.json.
        Writes <export>\Report\word\<document id> <stamp>.docx and returns the path.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$SourceFolder,
        [ValidateSet('AD', 'Servers', 'SharePoint')][string]$Area = 'AD',
        [string]$Language = 'sv',
        [string]$ConsultantLogo,
        [string]$CustomerLogo
    )

    $src = $SourceFolder
    $lang = if ("$Language" -eq 'en') { 'en' } else { 'sv' }
    $onPremRoot = Split-Path (Split-Path $PSScriptRoot)                     # Functions\Reports -> OnPrem
    $entraRoot = Join-Path (Split-Path $onPremRoot) 'Entra'
    $txtOn = @{}; $txtEn = @{}
    try { $txtOn = Read-AutodocJson -Path (Join-Path $onPremRoot 'Config\onPremText.json') -AsHashtable } catch { Write-Host "WARNING: onPremText.json could not be read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
    try { $txtEn = Read-AutodocJson -Path (Join-Path $entraRoot 'Config\wordText.json') -AsHashtable } catch { Write-Host "WARNING: wordText.json could not be read: $(Get-AutodocErrorDetail $_)" -ForegroundColor Yellow }
    function T($k) {
        foreach ($t in @($txtOn, $txtEn)) { $e = $t[$k]; if ($e -and "$($e[$lang])") { return "$($e[$lang])" } elseif ($e -and "$($e['en'])") { return "$($e['en'])" } }
        "[$k]"
    }
    function Cols($k) { @((T $k) -split '\|') }
    $prof = @{}
    try { $pp = Join-Path $entraRoot 'Config\WordReportProfile.json'; if (Test-Path $pp) { $prof = Read-AutodocJson -Path $pp -AsHashtable } } catch { $prof = @{} }
    $consultant = if ("$($prof.ConsultantCompany)") { "$($prof.ConsultantCompany)" } else { T 'ConsultantPlaceholder' }
    $author     = if ("$($prof.Author)") { "$($prof.Author)" } else { T 'AuthorPlaceholder' }
    $customer   = if ("$($prof.CustomerName)") { "$($prof.CustomerName)" } else { T 'CustomerPlaceholder' }
    $version    = if ("$($prof.Version)") { "$($prof.Version)" } else { '1.0' }
    $areaName   = Get-OnPremAreaName -Area $Area -Language $lang
    $docId      = "$(T 'Cover_Eyebrow') $areaName"
    $today      = Get-Date -Format 'yyyy-MM-dd'
    $logoDir = Join-Path $entraRoot 'files\cache\logos'
    function CachedLogo($base) { if (Test-Path $logoDir) { $f = Get-ChildItem -Path $logoDir -Filter "$base.*" -ErrorAction SilentlyContinue | Select-Object -First 1; if ($f) { return $f.FullName } }; '' }
    $consultantLogo = if ($ConsultantLogo -and (Test-Path $ConsultantLogo)) { $ConsultantLogo } elseif (CachedLogo 'companylogo') { CachedLogo 'companylogo' } elseif ("$($prof.ConsultantLogo)" -and (Test-Path "$($prof.ConsultantLogo)")) { "$($prof.ConsultantLogo)" } else { '' }
    $customerLogo   = if ($CustomerLogo -and (Test-Path $CustomerLogo)) { $CustomerLogo } elseif (CachedLogo 'clientlogo') { CachedLogo 'clientlogo' } elseif ("$($prof.CustomerLogo)" -and (Test-Path "$($prof.CustomerLogo)")) { "$($prof.CustomerLogo)" } else { '' }

    # ---- data ----
    function D($name) { @(Get-AutodocExportData -ExportFolder $src -BaseName $name 6>$null) }
    $forest = D 'ADForest' | Select-Object -First 1
    $adDomains = D 'ADDomains'; $dcs = D 'ADDomainControllers'; $sites = D 'ADSites'; $subnets = D 'ADSubnets'; $links = D 'ADSiteLinks'; $trusts = D 'ADTrusts'
    $ous = D 'ADOUs'; $users = D 'ADUsers'; $computers = D 'ADComputers'; $groups = D 'ADGroups'; $priv = D 'ADPrivilegedMembers'; $pwdPol = D 'ADPasswordPolicies'
    $gpos = D 'ADGPOs'; $svcAcc = D 'ADServiceAccounts'; $zones = D 'ADDnsZones'
    # customer name: the profile value if one is set, otherwise taken from the data (see Get-OnPremCustomerName)
    if (-not "$($prof.CustomerName)") {
        $found = Get-OnPremCustomerName -Forest $forest -AdDomains $adDomains -Users $users -Servers $srv -EntraRoot $entraRoot
        if ($found) { $customer = $found }
    }
    $srv = D 'ServerInfo'; $disks = D 'ServerDisks'; $net = D 'ServerNetwork'; $roles = D 'ServerRoles'; $services = D 'ServerServices'; $updates = D 'ServerUpdates'
    $shares = D 'ServerShares'; $admins = D 'ServerLocalAdmins'; $soft = D 'ServerSoftware'
    $adfs = D 'AdfsFarm'; $adfsNodes = D 'AdfsNodes'; $rps = D 'AdfsRelyingParties'; $cps = D 'AdfsClaimsProviders'; $adfsCerts = D 'AdfsCertificates'; $eps = D 'AdfsEndpoints'
    $iisSrv = D 'IisServers'; $iisSites = D 'IisSites'; $iisBind = D 'IisBindings'; $iisApps = D 'IisApplications'; $iisPools = D 'IisAppPools'
    $wapSrv = D 'WapServers'; $wapApps = D 'WapApplications'
    $dhcpSrv = D 'DhcpServers'; $dhcpScopes = D 'DhcpScopes'; $dhcpRes = D 'DhcpReservations'; $dhcpEx = D 'DhcpExclusions'; $dhcpFo = D 'DhcpFailover'
    $dnsSrv = D 'DnsServers'; $dnsZones = D 'DnsZones'; $dnsFwd = D 'DnsForwarders'
    $spFarm = D 'SPFarm' | Select-Object -First 1; $spServers = D 'SPServers'; $spWeb = D 'SPWebApplications'; $spAam = D 'SPAlternateUrls'; $spDbs = D 'SPContentDatabases'; $spSites = D 'SPSites'
    $spSa = D 'SPServiceApplications'; $spSi = D 'SPServiceInstances'; $spSol = D 'SPSolutions'; $spAcc = D 'SPManagedAccounts'
    $hasAD = [bool]($forest -or $adDomains.Count); $hasSrv = [bool]$srv.Count; $hasAdfs = [bool]$adfs.Count; $hasIis = [bool]$iisSrv.Count; $hasWap = [bool]$wapSrv.Count; $hasSp = [bool]$spFarm; $hasDhcp = [bool]$dhcpSrv.Count; $hasDns = [bool]$dnsSrv.Count
    # only the chapters of the chosen area
    switch ($Area) {
        'AD' { $hasSrv = $false; $hasDhcp = $false; $hasDns = $false; $hasAdfs = $false; $hasIis = $false; $hasWap = $false; $hasSp = $false }
        'Servers' { $hasAD = $false; $hasSp = $false }
        'SharePoint' { $hasAD = $false; $hasSrv = $false; $hasDhcp = $false; $hasDns = $false; $hasAdfs = $false; $hasIis = $false; $hasWap = $false }
    }
    if (-not ($hasAD -or $hasSrv -or $hasDhcp -or $hasDns -or $hasAdfs -or $hasIis -or $hasWap -or $hasSp)) { Write-Host "No $areaName data in $src - no document built." -ForegroundColor Yellow; return }
    $stampName = Split-Path $src -Leaf
    $collected = if ($stampName -match '^(\d{4}-\d{2}-\d{2})_(\d{2})\.(\d{2})') { "$($Matches[1]) $($Matches[2]):$($Matches[3])" } else { $stampName }

    # ---- OOXML building blocks ----
    function XmlEsc([string]$s) { if ($null -eq $s) { return '' }; $s -replace '&', '&amp;' -replace '<', '&lt;' -replace '>', '&gt;' }
    function Par([string]$Text = '', [string]$Style = '', [string]$Color = '', [switch]$Bold) {
        $ppr = if ($Style) { "<w:pPr><w:pStyle w:val='$Style'/></w:pPr>" } else { '' }
        $rpr = ''; if ($Bold) { $rpr += '<w:b/>' }; if ($Color) { $rpr += "<w:color w:val='$Color'/>" }; if ($rpr) { $rpr = "<w:rPr>$rpr</w:rPr>" }
        "<w:p>$ppr<w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc $Text)</w:t></w:r></w:p>"
    }
    function H1($t) { Par $t 'Heading1' }
    function H2($t) { Par $t 'Heading2' }
    function H3($t) { Par $t 'Heading3' }
    function Grey($t) { Par $t '' '808080' }
    function PageBreak { "<w:p><w:r><w:br w:type='page'/></w:r></w:p>" }
    function Num($n) { if ($null -eq $n -or "$n" -eq '') { return '' }; ([double]$n).ToString('N0', [Globalization.CultureInfo]::InvariantCulture) -replace ',', ' ' }
    function YN($v) { if ($v -eq $true -or "$v" -eq 'True') { T 'Yes' } elseif ($v -eq $false -or "$v" -eq 'False') { T 'No' } else { "$v" } }
    function Tbl([object[]]$Rows, [int[]]$ColW) {
        $grid = ($ColW | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
        $trs = ''
        for ($r = 0; $r -lt $Rows.Count; $r++) {
            $tcs = ''
            for ($c = 0; $c -lt $ColW.Count; $c++) {
                $hdr = ($r -eq 0)
                $shd = if ($hdr) { "<w:shd w:val='clear' w:color='auto' w:fill='0B2545'/>" } elseif ($r % 2 -eq 0) { "<w:shd w:val='clear' w:color='auto' w:fill='F4F6F9'/>" } else { '' }
                $rpr = if ($hdr) { "<w:rPr><w:b/><w:color w:val='FFFFFF'/><w:sz w:val='18'/></w:rPr>" } else { "<w:rPr><w:sz w:val='18'/></w:rPr>" }
                $tcs += "<w:tc><w:tcPr><w:tcW w:w='$($ColW[$c])' w:type='dxa'/>$shd</w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc "$($Rows[$r][$c])")</w:t></w:r></w:p></w:tc>"
            }
            $trs += "<w:tr>$(if ($r -eq 0) { '<w:trPr><w:tblHeader/></w:trPr>' })$tcs</w:tr>"
        }
        $total = ($ColW | Measure-Object -Sum).Sum
        "<w:tbl><w:tblPr><w:tblW w:w='$total' w:type='dxa'/><w:tblLayout w:type='fixed'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='0B2545'/><w:left w:val='nil'/><w:bottom w:val='single' w:sz='4' w:color='E1E6EC'/><w:right w:val='nil'/><w:insideH w:val='single' w:sz='4' w:color='E1E6EC'/><w:insideV w:val='nil'/></w:tblBorders><w:tblCellMar><w:top w:w='30' w:type='dxa'/><w:left w:w='80' w:type='dxa'/><w:bottom w:w='30' w:type='dxa'/><w:right w:w='80' w:type='dxa'/></w:tblCellMar></w:tblPr><w:tblGrid>$grid</w:tblGrid>$trs</w:tbl>$(Par '')"
    }
    # a table with a header from the language file; at most $Max rows, the rest is named in a note
    function DataTbl($colsKey, [int[]]$ColW, $rows, [string]$dataset, [int]$Max = 400) {
        $rows = @($rows)
        if (-not $rows.Count) { return (Grey (T 'NotInExport')) }
        $out = Tbl (@(, (Cols $colsKey)) + @($rows | Select-Object -First $Max)) $ColW
        if ($rows.Count -gt $Max) { $out += Grey ((T 'MoreInExport') -f $Max, $rows.Count, $dataset) }
        $out
    }
    # label / value pairs: either a list of two-item arrays or a flat list label, value, label, value ...
    function Pairs([object[]]$Items) {
        $ps = if ($Items.Count -and $Items[0] -is [array]) { $Items } else { for ($i = 0; $i -lt $Items.Count; $i += 2) { , @($Items[$i], $(if ($i + 1 -lt $Items.Count) { $Items[$i + 1] } else { '' })) } }
        (New-AdWordFactTable -Pairs @($ps)) + (Par '')
    }

    # logos
    $images = [System.Collections.Generic.List[object]]::new(); $script:onPremImg = 0
    function Logo($path, $maxIn) {
        if (-not $path -or -not (Test-Path $path)) { return '' }
        $script:onPremImg++
        $ext = ([System.IO.Path]::GetExtension($path)).TrimStart('.').ToLower(); if ($ext -eq 'jpeg') { $ext = 'jpg' }
        $media = "image$($script:onPremImg).$ext"; $rel = "rIdImg$($script:onPremImg)"
        $w = 0; $h = 0
        try { Add-Type -AssemblyName System.Drawing -ErrorAction Stop; $img = [System.Drawing.Image]::FromFile($path); $w = $img.Width; $h = $img.Height; $img.Dispose() } catch { Write-Host "  Logo size not read, a default height is used: $($_.Exception.Message)" -ForegroundColor DarkGray }
        $hIn = if ($w -gt 0) { [math]::Round($maxIn * $h / $w, 3) } else { [math]::Round($maxIn * 0.4, 3) }
        $cx = [int]($maxIn * 914400); $cy = [int]($hIn * 914400); $id = $script:onPremImg
        $images.Add(@{ Path = $path; Media = $media; Rel = $rel })
        "<w:drawing><wp:inline distT='0' distB='0' distL='0' distR='0' xmlns:wp='http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing'><wp:extent cx='$cx' cy='$cy'/><wp:docPr id='$id' name='Logo$id'/><a:graphic xmlns:a='http://schemas.openxmlformats.org/drawingml/2006/main'><a:graphicData uri='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:pic xmlns:pic='http://schemas.openxmlformats.org/drawingml/2006/picture'><pic:nvPicPr><pic:cNvPr id='$id' name='Logo$id'/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed='$rel'/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x='0' y='0'/><a:ext cx='$cx' cy='$cy'/></a:xfrm><a:prstGeom prst='rect'><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing>"
    }

    # ---- figures ----
    $now = Get-Date
    $enabledUsers = @($users | Where-Object { "$($_.Enabled)" -eq 'True' })
    $logonAge = { param($u) if ("$($u.LastLogonDate)") { try { ($now - [datetime]"$($u.LastLogonDate)").TotalDays } catch { $null } } else { $null } }
    $u90 = 0; $uOld = 0; $uNever = 0
    foreach ($u in $enabledUsers) { $a = & $logonAge $u; if ($null -eq $a) { $uNever++ } elseif ($a -le 90) { $u90++ } else { $uOld++ } }
    $partNames = @(); if ($hasAD) { $partNames += T 'Part_AD' }; if ($hasSrv) { $partNames += T 'Part_Server' }; if ($hasDhcp) { $partNames += T 'Part_Dhcp' }; if ($hasDns) { $partNames += T 'Part_Dns' }; if ($hasAdfs) { $partNames += T 'Part_Adfs' }; if ($hasIis) { $partNames += T 'Part_Iis' }; if ($hasWap) { $partNames += T 'Part_Wap' }; if ($hasSp) { $partNames += T 'Part_SharePoint' }
    $envName = if ($forest) { "$($forest.Name)" } elseif ($srv.Count) { "$(@($srv)[0].Domain)" } else { $customer }
    $title = if ($forest) { "$($forest.Name)" } elseif ($srv.Count) { "$(@($srv)[0].Domain)" } else { T 'Cover_Sub1' }

    $sb = [System.Text.StringBuilder]::new()
    # ---- cover ----
    $brief = @()
    if ($hasAD) { $brief += @{ V = (Num $adDomains.Count); L = (T 'Brief_Domains') }; $brief += @{ V = (Num $dcs.Count); L = (T 'Brief_DCs') }; $brief += @{ V = (Num $users.Count); L = (T 'Brief_Users') } }
    if ($hasSrv) { $brief += @{ V = (Num $srv.Count); L = (T 'Brief_Servers') } }
    if ($hasDhcp -and $brief.Count -lt 4) { $brief += @{ V = (Num @($dhcpScopes).Count); L = (T 'Brief_Scopes') } }
    if ($hasDns -and $brief.Count -lt 4) { $brief += @{ V = (Num @($dnsZones | Select-Object Zone -Unique).Count); L = (T 'Brief_Zones') } }
    if ($hasAdfs -and $brief.Count -lt 4) { $brief += @{ V = (Num @($rps | Select-Object Name -Unique).Count); L = (T 'Brief_RPs') } }
    if ($hasIis -and $brief.Count -lt 4) { $brief += @{ V = (Num $iisSites.Count); L = (T 'Brief_Sites') } }
    if ($hasWap -and $brief.Count -lt 4) { $brief += @{ V = (Num $wapApps.Count); L = (T 'Brief_WapApps') } }
    if ($hasSp) { $brief += @{ V = (Num $spServers.Count); L = (T 'Brief_Servers') }; $brief += @{ V = (Num $spWeb.Count); L = (T 'Brief_WebApps') }; $brief += @{ V = (Num $spSites.Count); L = (T 'Brief_SiteCollections') }; $brief += @{ V = (Num $spDbs.Count); L = (T 'Brief_ContentDbs') } }
    $meta = @(
        , @((T 'Cover_Customer'), $customer)
        , @((T 'Cover_Env'), $envName)
        , @((T 'Cover_Export'), $collected)
        , @((T 'Cover_Version'), "$version · $today")
        , @((T 'Cover_By'), $author)
        , @((T 'Cover_Class'), $(if ("$($prof.Classification)") { "$($prof.Classification)" } else { T 'Cover_ClassDefault' }))
    )
    [void]$sb.Append((New-AdWordCover -Eyebrow (T 'Cover_Eyebrow') -Accent '0F6CBD' -Title $title -Sub1 $areaName -Sub2 ($partNames -join ' · ') `
                -Meta $meta -BriefTitle (T 'Cover_Brief') -Brief @($brief | Select-Object -First 4) -ConsultantDrawing (Logo $consultantLogo 1.6) -ConsultantText "[$("$consultant".Trim('[', ']')) logo]" `
                -CustomerDrawing (Logo $customerLogo 2.6) -CustomerText (T 'Cover_CustomerLogo') -DocTitle $docId -Date $today -InfoTitle (T 'Cover_Info')))
    [void]$sb.Append((Par (T 'TOC_Title') 'TOCHeading'))
    [void]$sb.Append("<w:p><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> TOC \o &quot;1-3&quot; \h \z \u </w:instrText></w:r><w:r><w:fldChar w:fldCharType='separate'/></w:r><w:r><w:t xml:space='preserve'>$(XmlEsc (T 'TOC_Placeholder'))</w:t></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r></w:p>")
    [void]$sb.Append((PageBreak))

    # ---- summary and introduction ----
    [void]$sb.Append((H1 (T 'Sum_H')))
    [void]$sb.Append((Par ((T 'Sum_p') -f $envName, $collected, ($partNames -join ', '))))
    $facts = @()
    if ($hasAD) {
        $facts += , @((T 'AD_F_Domains'), (Num $adDomains.Count)); $facts += , @((T 'AD_DC_H'), (Num $dcs.Count)); $facts += , @((T 'AD_F_Sites'), (Num $sites.Count))
        $facts += , @((T 'AD_U_Total'), (Num $users.Count)); $facts += , @((T 'AD_Comp_H'), (Num $computers.Count)); $facts += , @((T 'AD_Groups_H'), (Num $groups.Count))
        $facts += , @((T 'AD_GPO_H'), (Num $gpos.Count)); $facts += , @((T 'AD_OU_H'), (Num $ous.Count))
    }
    if ($hasSrv) { $facts += , @((T 'Part_Server'), (Num $srv.Count)) }
    if ($hasDhcp) { $facts += , @((T 'Part_Dhcp'), (Num $dhcpSrv.Count)); $facts += , @((T 'Brief_Scopes'), (Num $dhcpScopes.Count)); $facts += , @((T 'Dhcp_Res_H'), (Num $dhcpRes.Count)) }
    if ($hasDns) { $facts += , @((T 'Part_Dns'), (Num $dnsSrv.Count)); $facts += , @((T 'Brief_Zones'), (Num @($dnsZones | Select-Object Zone -Unique).Count)) }
    if ($hasAdfs) { $facts += , @((T 'Adfs_Rp_H'), (Num @($rps | Select-Object Name -Unique).Count)) }
    if ($hasIis) { $facts += , @((T 'Iis_Sites_H'), (Num $iisSites.Count)); $facts += , @((T 'Iis_Pool_H'), (Num $iisPools.Count)) }
    if ($hasWap) { $facts += , @((T 'Wap_Srv_H'), (Num $wapSrv.Count)); $facts += , @((T 'Wap_App_H'), (Num $wapApps.Count)) }
    if ($hasSp) {
        $facts += , @((T 'Sp_K_Build'), "$($spFarm.BuildVersion)"); $facts += , @((T 'Sp_Srv_H'), (Num $spServers.Count)); $facts += , @((T 'Sp_Web_H'), (Num $spWeb.Count))
        $facts += , @((T 'Sp_Db_H'), (Num $spDbs.Count)); $facts += , @((T 'Sp_Site_H'), (Num $spSites.Count)); $facts += , @((T 'Sp_Sa_H'), (Num $spSa.Count))
    }
    [void]$sb.Append((H2 (T 'Sum_Facts_H')))
    [void]$sb.Append((Pairs $facts))
    [void]$sb.Append((H1 (T 'Intro_H')))
    foreach ($k in 'Intro_p1', 'Intro_p2', 'Intro_p3') { [void]$sb.Append((Par (T $k))) }
    [void]$sb.Append((H2 (T 'Ver_H')))
    [void]$sb.Append((Tbl @((Cols 'Ver_Cols'), @($version, $today, (T 'Ver_First'), $author)) @(1200, 1600, 4170, 2100)))
    [void]$sb.Append((H2 (T 'Contacts_H')))
    [void]$sb.Append((Grey (T 'Manual')))
    [void]$sb.Append((PageBreak))

    # ================= Active Directory =================
    if ($hasAD) {
        [void]$sb.Append((H1 (T 'Part_AD')))
        [void]$sb.Append((Par (T 'AD_intro')))
        [void]$sb.Append((H2 (T 'AD_Forest_H')))
        if ($forest) {
            [void]$sb.Append((Pairs @(
                        (T 'AD_F_Name'), "$($forest.Name)", (T 'AD_F_Root'), "$($forest.RootDomain)", (T 'AD_F_Mode'), "$($forest.ForestMode)", (T 'AD_F_Schema'), "$($forest.SchemaVersion)",
                        (T 'AD_F_SchemaMaster'), "$($forest.SchemaMaster)", (T 'AD_F_DNM'), "$($forest.DomainNamingMaster)", (T 'AD_F_Recycle'), "$($forest.RecycleBin)", (T 'AD_F_Upn'), $(if ("$($forest.UPNSuffixes)") { "$($forest.UPNSuffixes)" } else { '–' })
                    )))
            [void]$sb.Append((Par "$((T 'AD_F_Domains')): $($forest.Domains)"))
            [void]$sb.Append((Par "$((T 'AD_F_GC')): $($forest.GlobalCatalogs)"))
        }
        else { [void]$sb.Append((Grey (T 'NotInExport'))) }

        [void]$sb.Append((H2 (T 'AD_Domains_H')))
        [void]$sb.Append((DataTbl 'AD_Domains_Cols' @(1900, 1100, 1350, 1600, 1550, 1570) @($adDomains | ForEach-Object { , @($_.Domain, $_.NetBIOSName, $_.DomainMode, $_.PDCEmulator, $_.RIDMaster, $_.InfrastructureMaster) }) 'ADDomains'))

        [void]$sb.Append((H2 (T 'AD_DC_H')))
        [void]$sb.Append((DataTbl 'AD_DC_Cols' @(1700, 1200, 1000, 1050, 1700, 500, 800, 1120) @($dcs | Sort-Object Domain, HostName | ForEach-Object { , @($_.HostName, $_.Domain, $_.Site, $_.IPv4Address, $_.OperatingSystem, (YN $_.IsGlobalCatalog), (YN $_.IsReadOnly), $_.OperationMasterRoles) }) 'ADDomainControllers'))

        [void]$sb.Append((H2 (T 'AD_Sites_H')))
        [void]$sb.Append((Par ((T 'AD_Sites_p') -f (Num $sites.Count), (Num $subnets.Count), (Num $links.Count))))
        [void]$sb.Append((DataTbl 'AD_Sites_Cols' @(1800, 2600, 2600, 2070) @($sites | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Subnets, $_.DomainControllers, $_.Description) }) 'ADSites'))
        [void]$sb.Append((H3 (T 'AD_Subnets_H')))
        [void]$sb.Append((DataTbl 'AD_Subnets_Cols' @(2000, 2200, 2000, 2870) @($subnets | Sort-Object Site, Name | ForEach-Object { , @($_.Name, $_.Site, $_.Location, $_.Description) }) 'ADSubnets'))
        [void]$sb.Append((H3 (T 'AD_Links_H')))
        [void]$sb.Append((Par (T 'AD_Links_p')))
        [void]$sb.Append((DataTbl 'AD_Links_Cols' @(2200, 1700, 1600, 3570) @($links | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Cost, $_.ReplicationInterval, $_.Sites) }) 'ADSiteLinks'))

        [void]$sb.Append((H2 (T 'AD_Trusts_H')))
        if ($trusts.Count) { [void]$sb.Append((DataTbl 'AD_Trusts_Cols' @(1500, 1700, 1100, 1100, 1100, 1300, 1270) @($trusts | ForEach-Object { , @($_.Domain, $_.Target, $_.Direction, $_.TrustType, (YN $_.ForestTransitive), (YN $_.SelectiveAuthentication), (YN $_.SIDFilteringQuarantined)) }) 'ADTrusts')) }
        else { [void]$sb.Append((Par (T 'AD_Trusts_None'))) }

        [void]$sb.Append((H2 (T 'AD_OU_H')))
        [void]$sb.Append((Par ((T 'AD_OU_p') -f (Num $ous.Count), (Num @($ous | Where-Object { [int]$_.LinkedGPOs -gt 0 }).Count), (Num @($ous | Where-Object { "$($_.ProtectedFromAccidentalDeletion)" -eq 'True' }).Count))))
        [void]$sb.Append((DataTbl 'AD_OU_Cols' @(4600, 1100, 900, 2470) @($ous | Sort-Object CanonicalName | ForEach-Object { , @($_.CanonicalName, $_.LinkedGPOs, (YN $_.ProtectedFromAccidentalDeletion), $_.Description) }) 'ADOUs' 300))

        [void]$sb.Append((H2 (T 'AD_Users_H')))
        [void]$sb.Append((Pairs @(
                        (T 'AD_U_Total'), (Num $users.Count), (T 'AD_U_Enabled'), (Num $enabledUsers.Count), (T 'AD_U_Disabled'), (Num ($users.Count - $enabledUsers.Count)), (T 'AD_U_PwdNever'), (Num @($enabledUsers | Where-Object { "$($_.PasswordNeverExpires)" -eq 'True' }).Count),
                        (T 'AD_U_Logon90'), (Num $u90), (T 'AD_U_NoLogon90'), (Num $uOld), (T 'AD_U_Never'), (Num $uNever), (T 'AD_U_Spn'), (Num @($users | Where-Object { "$($_.HasSPN)" -eq 'True' }).Count),
                        (T 'AD_U_AdminCount'), (Num @($users | Where-Object { [int]$_.AdminCount -eq 1 }).Count)
                    )))
        [void]$sb.Append((Grey (T 'AD_U_p')))
        if ($adDomains.Count -gt 1) {
            [void]$sb.Append((DataTbl 'AD_U_PerDomain_Cols' @(3500, 1850, 1850, 1870) @($users | Group-Object Domain | Sort-Object Name | ForEach-Object { $e = @($_.Group | Where-Object { "$($_.Enabled)" -eq 'True' }).Count; , @($_.Name, (Num $_.Count), (Num $e), (Num ($_.Count - $e))) }) 'ADUsers'))
        }

        [void]$sb.Append((H2 (T 'AD_Comp_H')))
        $compEnabled = @($computers | Where-Object { "$($_.Enabled)" -eq 'True' }).Count
        [void]$sb.Append((Par ((T 'AD_Comp_p') -f (Num $computers.Count), (Num $compEnabled))))
        [void]$sb.Append((DataTbl 'AD_Comp_Cols' @(5470, 1800, 1800) @($computers | Group-Object { if ("$($_.OperatingSystem)") { "$($_.OperatingSystem)" } else { '–' } } | Sort-Object Count -Descending | ForEach-Object { , @($_.Name, (Num @($_.Group | Where-Object { "$($_.Enabled)" -eq 'True' }).Count), (Num $_.Count)) }) 'ADComputers'))

        [void]$sb.Append((H2 (T 'AD_Groups_H')))
        [void]$sb.Append((Par ((T 'AD_Groups_p') -f (Num $groups.Count), (Num @($groups | Where-Object { [int]$_.MemberCount -eq 0 }).Count))))
        [void]$sb.Append((DataTbl 'AD_Groups_Cols' @(3070, 3000, 3000) @($groups | Group-Object GroupScope | Sort-Object Name | ForEach-Object { , @($_.Name, (Num @($_.Group | Where-Object { "$($_.GroupCategory)" -eq 'Security' }).Count), (Num @($_.Group | Where-Object { "$($_.GroupCategory)" -eq 'Distribution' }).Count)) }) 'ADGroups'))
        [void]$sb.Append((H3 (T 'AD_Groups_Big_H')))
        [void]$sb.Append((DataTbl 'AD_Groups_Big_Cols' @(3170, 2000, 1300, 1400, 1200) @($groups | Sort-Object { [int]$_.MemberCount } -Descending | Select-Object -First 15 | ForEach-Object { , @($_.Name, $_.Domain, $_.GroupScope, $_.GroupCategory, (Num $_.MemberCount)) }) 'ADGroups'))

        [void]$sb.Append((H2 (T 'AD_Priv_H')))
        [void]$sb.Append((Par (T 'AD_Priv_p')))
        [void]$sb.Append((DataTbl 'AD_Priv_Cols' @(2200, 2400, 700, 3770) @($priv | Group-Object Domain, Group | ForEach-Object {
                        $m = @($_.Group | Where-Object { "$($_.Member)" } | ForEach-Object { "$($_.Member)$(if ("$($_.MemberType)" -and "$($_.MemberType)" -ne 'user') { " ($($_.MemberType))" })" })
                        , @(@($_.Group)[0].Group, @($_.Group)[0].Domain, $m.Count, ($m -join ', '))
                    }) 'ADPrivilegedMembers'))

        [void]$sb.Append((H2 (T 'AD_Pwd_H')))
        [void]$sb.Append((DataTbl 'AD_Pwd_Cols' @(1700, 1700, 850, 850, 950, 1000, 1000, 1020) @($pwdPol | ForEach-Object { , @($_.Name, $_.AppliesTo, $_.MinPasswordLength, $_.PasswordHistoryCount, (YN $_.ComplexityEnabled), $_.MaxPasswordAge, $_.LockoutThreshold, $_.LockoutDuration) }) 'ADPasswordPolicies'))

        [void]$sb.Append((H2 (T 'AD_GPO_H')))
        [void]$sb.Append((Par ((T 'AD_GPO_p') -f (Num $gpos.Count), (Num @($gpos | Where-Object { [int]$_.LinkCount -gt 0 }).Count))))
        [void]$sb.Append((DataTbl 'AD_GPO_Cols' @(3000, 1600, 1900, 900, 1670) @($gpos | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Domain, $_.Status, $_.LinkCount, $_.Modified) }) 'ADGPOs' 300))

        [void]$sb.Append((H2 (T 'AD_Svc_H')))
        [void]$sb.Append((DataTbl 'AD_Svc_Cols' @(1800, 1500, 700, 900, 2200, 1970) @($svcAcc | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Domain, $_.Type, (YN $_.Enabled), $_.AllowedToRetrievePassword, $_.HostComputers) }) 'ADServiceAccounts'))

        [void]$sb.Append((H2 (T 'AD_Dns_H')))
        [void]$sb.Append((DataTbl 'AD_Dns_Cols' @(3570, 2000, 2200, 1300) @($zones | Sort-Object Reverse, Zone | ForEach-Object { , @($_.Zone, $_.Domain, $_.Partition, (YN $_.Reverse)) }) 'ADDnsZones'))
        [void]$sb.Append((PageBreak))
    }

    # ================= Windows servers =================
    if ($hasSrv) {
        [void]$sb.Append((H1 (T 'Part_Server')))
        [void]$sb.Append((Par (T 'Srv_intro')))
        [void]$sb.Append((H2 (T 'Srv_Overview_H')))
        [void]$sb.Append((DataTbl 'Srv_Overview_Cols' @(1700, 2700, 1500, 1000, 900, 1270) @($srv | Sort-Object ComputerName | ForEach-Object { , @($_.ComputerName, $_.OperatingSystem, $_.DomainRole, $_.LogicalProcessors, $_.MemoryGB, $_.LastBootUpTime) }) 'ServerInfo'))
        foreach ($s in @($srv | Sort-Object ComputerName)) {
            $cn = "$($s.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $cn }) }
            [void]$sb.Append((H2 $cn))
            [void]$sb.Append((Pairs @(
                        (T 'Srv_K_Fqdn'), "$($s.Fqdn)", (T 'Srv_K_Domain'), "$($s.Domain)", (T 'Srv_K_Role'), "$($s.DomainRole)", (T 'Srv_K_OS'), "$($s.OperatingSystem)",
                        (T 'Srv_K_Build'), "$($s.Version)", (T 'Srv_K_Install'), "$($s.InstallDate)", (T 'Srv_K_Boot'), "$($s.LastBootUpTime)", (T 'Srv_K_Hw'), "$($s.Manufacturer) $($s.Model)".Trim(),
                        (T 'Srv_K_Serial'), "$($s.SerialNumber)", (T 'Srv_K_Cpu'), "$($s.Processor)", (T 'Srv_K_Cores'), "$($s.Sockets) / $($s.Cores) / $($s.LogicalProcessors)", (T 'Srv_K_Mem'), "$($s.MemoryGB) GB",
                        (T 'Srv_K_Tz'), "$($s.TimeZone)", (T 'Srv_K_Ps'), "$($s.PowerShell)"
                    )))
            [void]$sb.Append((H3 (T 'Srv_Disks_H')))
            [void]$sb.Append((DataTbl 'Srv_Disks_Cols' @(1200, 2400, 1500, 1900, 2070) @(& $of $disks | ForEach-Object { , @($_.Drive, $_.Label, $_.FileSystem, $_.SizeGB, $_.FreeGB) }) 'ServerDisks'))
            [void]$sb.Append((H3 (T 'Srv_Net_H')))
            [void]$sb.Append((DataTbl 'Srv_Net_Cols' @(2300, 1500, 1300, 1300, 1970, 700) @(& $of $net | ForEach-Object { , @($_.Adapter, $_.IPAddress, $_.Subnet, $_.Gateway, $_.DnsServers, (YN $_.DhcpEnabled)) }) 'ServerNetwork'))
            $r = & $of $roles
            [void]$sb.Append((H3 (T 'Srv_Roles_H')))
            if ($r.Count) { [void]$sb.Append((Par ((T 'Srv_Roles_p') -f $r.Count))); [void]$sb.Append((Par (($r | Sort-Object Name | ForEach-Object { "$($_.Name)" }) -join ' · '))) }
            else { [void]$sb.Append((Grey (T 'NotInExport'))) }
            $sv = & $of $services
            [void]$sb.Append((H3 (T 'Srv_Svc_H')))
            [void]$sb.Append((Par ((T 'Srv_Svc_p') -f $sv.Count)))
            [void]$sb.Append((DataTbl 'Srv_Svc_Cols' @(3800, 1300, 1300, 2670) @($sv | Sort-Object DisplayName | ForEach-Object { , @($_.DisplayName, $_.StartMode, $_.State, $_.Account) }) 'ServerServices'))
            $up = & $of $updates
            [void]$sb.Append((H3 (T 'Srv_Upd_H')))
            if ($up.Count) {
                $sorted = @($up | Sort-Object { "$($_.InstalledOn)" } -Descending)
                [void]$sb.Append((Par ((T 'Srv_Upd_p') -f $up.Count, $(if ("$($sorted[0].InstalledOn)") { "$($sorted[0].HotFixId) ($($sorted[0].InstalledOn))" } else { '–' }))))
                [void]$sb.Append((DataTbl 'Srv_Upd_Cols' @(2500, 3500, 3070) @($sorted | ForEach-Object { , @($_.HotFixId, $_.Description, $_.InstalledOn) }) 'ServerUpdates' 15))
            }
            else { [void]$sb.Append((Grey (T 'NotInExport'))) }
            $sh = @(& $of $shares | Where-Object { "$($_.Special)" -ne 'True' })
            [void]$sb.Append((H3 (T 'Srv_Share_H')))
            if ($sh.Count) { [void]$sb.Append((DataTbl 'Srv_Share_Cols' @(2000, 3800, 3270) @($sh | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Path, $_.Description) }) 'ServerShares')) }
            else { [void]$sb.Append((Par (T 'Srv_Share_None'))) }
            [void]$sb.Append((H3 (T 'Srv_Admin_H')))
            if ("$($s.DomainRole)" -match 'domain controller') { [void]$sb.Append((Par (T 'Srv_Admin_DC'))) }
            else { [void]$sb.Append((DataTbl 'Srv_Admin_Cols' @(4500, 2000, 2570) @(& $of $admins | ForEach-Object { , @($_.Member, $_.ObjectClass, $_.Source) }) 'ServerLocalAdmins')) }
            [void]$sb.Append((H3 (T 'Srv_Soft_H')))
            [void]$sb.Append((DataTbl 'Srv_Soft_Cols' @(4500, 1800, 2770) @(& $of $soft | Sort-Object Name | ForEach-Object { , @($_.Name, $_.Version, $_.Publisher) }) 'ServerSoftware'))
        }
        [void]$sb.Append((PageBreak))
    }

    # ================= DHCP =================
    $dynText = { param($v) switch ("$v") { 'Always' { T 'Dhcp_Dyn_Always' } 'OnClientRequest' { T 'Dhcp_Dyn_OnClientRequest' } 'Never' { T 'Dhcp_Dyn_Never' } default { "$v" } } }
    if ($hasDhcp) {
        [void]$sb.Append((H1 (T 'Part_Dhcp')))
        [void]$sb.Append((Par (T 'Dhcp_intro')))
        [void]$sb.Append((H2 (T 'Dhcp_Srv_H')))
        [void]$sb.Append((DataTbl 'Dhcp_Srv_Cols' @(2000, 1300, 900, 1100, 1100, 1300, 1370) @($dhcpSrv | Sort-Object ComputerName | ForEach-Object { , @($_.ServerName, (YN $_.AuthorizedInAD), $_.Version, $_.ScopesIPv4, $_.ScopesIPv6, $_.Reservations, $_.FailoverRelationships) }) 'DhcpServers'))
        foreach ($s in @($dhcpSrv | Sort-Object ComputerName)) {
            $cn = "$($s.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $cn }) }
            [void]$sb.Append((H2 "$(if ("$($s.ServerName)") { $s.ServerName } else { $cn })"))
            [void]$sb.Append((Pairs @(
                        (T 'Dhcp_K_Auth'), (YN $s.AuthorizedInAD), (T 'Dhcp_K_Version'), "$($s.Version)", (T 'Dhcp_K_Joined'), (YN $s.DomainJoined), (T 'Dhcp_K_Conflict'), "$($s.ConflictDetectionAttempts)",
                        (T 'Dhcp_K_Audit'), (YN $s.AuditLogEnabled), (T 'Dhcp_K_AuditPath'), "$($s.AuditLogPath)", (T 'Dhcp_K_AuditMax'), "$($s.AuditLogMaxMB)",
                        (T 'Dhcp_K_Router'), "$($s.ServerRouter)", (T 'Dhcp_K_DnsSrv'), "$($s.ServerDnsServers)", (T 'Dhcp_K_Domain'), "$($s.ServerDomainName)"
                    )))
            [void]$sb.Append((H3 (T 'Dhcp_DynDns_H')))
            [void]$sb.Append((Pairs @(
                        (T 'Dhcp_K_DynUpd'), (& $dynText $s.DnsDynamicUpdates), (T 'Dhcp_K_DynDelete'), (YN $s.DnsDeleteOnLeaseExpiry), (T 'Dhcp_K_DynOld'), (YN $s.DnsUpdateOlderClients),
                        (T 'Dhcp_K_DynPtr'), (YN $s.DnsDisablePtrUpdate), (T 'Dhcp_K_DynProt'), (YN $s.DnsNameProtection),
                        (T 'Dhcp_K_Cred'), (YN $s.DnsCredentialConfigured), (T 'Dhcp_K_CredAcc'), $(if ("$($s.DnsCredentialAccount)") { "$($s.DnsCredentialAccount)" } else { T 'Dhcp_Cred_None' })
                    )))
            $sc = @(& $of $dhcpScopes)
            [void]$sb.Append((H3 (T 'Dhcp_Scope_H')))
            [void]$sb.Append((Par ((T 'Dhcp_Scope_p') -f @($sc | Where-Object { "$($_.Family)" -eq 'IPv4' }).Count, @($sc | Where-Object { "$($_.Family)" -eq 'IPv6' }).Count, @($sc | Where-Object { "$($_.State)" -eq 'Active' }).Count)))
            [void]$sb.Append((DataTbl 'Dhcp_Scope_Cols' @(1250, 1400, 1950, 1100, 800, 700, 900, 970) @($sc | Sort-Object Family, Scope | ForEach-Object {
                            $range = if ("$($_.StartRange)") { "$($_.StartRange) - $($_.EndRange)" } else { "$($_.SubnetMask)" }
                            , @("$($_.Scope)", "$($_.Name)", $range, "$($_.LeaseDuration)", "$($_.State)", (Num $_.Free), (Num $_.InUse), "$($_.PercentInUse)")
                        }) 'DhcpScopes'))
            [void]$sb.Append((H3 (T 'Dhcp_Opt_H')))
            [void]$sb.Append((Grey (T 'Dhcp_Opt_p')))
            [void]$sb.Append((DataTbl 'Dhcp_Opt_Cols' @(1500, 1800, 2400, 1900, 1470) @($sc | Sort-Object Family, Scope | ForEach-Object { , @("$($_.Scope)", "$($_.Router)", "$($_.DnsServers)", "$($_.DomainName)", (& $dynText $_.DnsDynamicUpdates)) }) 'DhcpScopes'))
            $ex = @(& $of $dhcpEx)
            [void]$sb.Append((H3 (T 'Dhcp_Ex_H')))
            if ($ex.Count) { [void]$sb.Append((DataTbl 'Dhcp_Ex_Cols' @(3000, 3000, 3070) @($ex | Sort-Object Scope | ForEach-Object { , @("$($_.Scope)", "$($_.StartRange)", "$($_.EndRange)") }) 'DhcpExclusions')) }
            else { [void]$sb.Append((Par (T 'Dhcp_Ex_None'))) }
            $rs = @(& $of $dhcpRes)
            [void]$sb.Append((H3 (T 'Dhcp_Res_H')))
            if ($rs.Count) {
                [void]$sb.Append((Par ((T 'Dhcp_Res_p') -f (Num $rs.Count))))
                [void]$sb.Append((DataTbl 'Dhcp_Res_Cols' @(1400, 1500, 2000, 2000, 2170) @($rs | Sort-Object Scope, IPAddress | ForEach-Object { , @("$($_.Scope)", "$($_.IPAddress)", "$($_.Name)", "$($_.ClientId)", "$($_.Description)") }) 'DhcpReservations' 300))
            }
            else { [void]$sb.Append((Par (T 'Dhcp_Res_None'))) }
            $fo = @(& $of $dhcpFo)
            [void]$sb.Append((H3 (T 'Dhcp_Fo_H')))
            if ($fo.Count) { [void]$sb.Append((DataTbl 'Dhcp_Fo_Cols' @(1500, 1500, 1200, 1000, 1200, 1200, 1470) @($fo | ForEach-Object { , @("$($_.Name)", "$($_.PartnerServer)", "$($_.Mode)", "$($_.ServerRole)", $(if ("$($_.Mode)" -eq 'LoadBalance') { "$($_.LoadBalancePercent)" } else { "$($_.ReservePercent)" }), "$($_.State)", "$($_.Scopes)") }) 'DhcpFailover')) }
            else { [void]$sb.Append((Par (T 'Dhcp_Fo_None'))) }
        }
        [void]$sb.Append((PageBreak))
    }

    # ================= DNS =================
    $updText = { param($v) switch ("$v") { 'None' { T 'Dns_Upd_None' } 'Secure' { T 'Dns_Upd_Secure' } 'NonsecureAndSecure' { T 'Dns_Upd_NonsecureAndSecure' } default { "$v" } } }
    if ($hasDns) {
        [void]$sb.Append((H1 (T 'Part_Dns')))
        [void]$sb.Append((Par (T 'Dns_intro')))
        [void]$sb.Append((H2 (T 'Dns_Srv_H')))
        [void]$sb.Append((DataTbl 'Dns_Srv_Cols' @(2000, 1200, 800, 1000, 2000, 1000, 1070) @($dnsSrv | Sort-Object ComputerName | ForEach-Object { , @($_.ServerName, $_.Version, $_.Zones, (YN $_.RecursionEnabled), $_.Forwarders, (YN $_.ScavengingEnabled), (YN $_.DnsSecValidation)) }) 'DnsServers'))
        foreach ($s in @($dnsSrv | Sort-Object ComputerName)) {
            $cn = "$($s.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $cn }) }
            [void]$sb.Append((H2 "$(if ("$($s.ServerName)") { $s.ServerName } else { $cn })"))
            [void]$sb.Append((Pairs @(
                        (T 'Dns_K_Version'), "$($s.Version)", (T 'Dns_K_Listen'), "$($s.ListeningAddresses)", (T 'Dns_K_Rec'), (YN $s.RecursionEnabled), (T 'Dns_K_RecTimeout'), "$($s.RecursionTimeoutSeconds)",
                        (T 'Dns_K_Secure'), (YN $s.SecureResponses), (T 'Dns_K_Fwd'), "$($s.Forwarders)", (T 'Dns_K_FwdTimeout'), "$($s.ForwarderTimeoutSeconds)", (T 'Dns_K_RootHints'), (YN $s.UseRootHints),
                        (T 'Dns_K_Cond'), "$($s.ConditionalForwarders)", (T 'Dns_K_Scv'), (YN $s.ScavengingEnabled), (T 'Dns_K_ScvInt'), "$($s.ScavengingInterval)", (T 'Dns_K_NoRefresh'), "$($s.DefaultNoRefreshInterval)",
                        (T 'Dns_K_Refresh'), "$($s.DefaultRefreshInterval)", (T 'Dns_K_LastScv'), "$($s.LastScavenge)", (T 'Dns_K_DnsSec'), (YN $s.DnsSecValidation), (T 'Dns_K_Signed'), "$($s.SignedZones)",
                        (T 'Dns_K_Block'), (YN $s.BlockListEnabled), (T 'Dns_K_BlockList'), "$($s.BlockList)"
                    )))
            $zs = @(& $of $dnsZones)
            [void]$sb.Append((H3 (T 'Dns_Zone_H')))
            [void]$sb.Append((Par ((T 'Dns_Zone_p') -f $zs.Count, @($zs | Where-Object { "$($_.Lookup)" -eq 'Forward' }).Count, @($zs | Where-Object { "$($_.Lookup)" -eq 'Reverse' }).Count, @($zs | Where-Object { "$($_.AdIntegrated)" -eq 'True' }).Count)))
            [void]$sb.Append((DataTbl 'Dns_Zone_Cols' @(2800, 1100, 1100, 1400, 1700, 970) @($zs | Sort-Object Lookup, Zone | ForEach-Object { , @("$($_.Zone)", "$($_.ZoneType)", (YN $_.AdIntegrated), "$($_.ReplicationScope)", (& $updText $_.DynamicUpdate), (YN $_.Signed)) }) 'DnsZones'))
            $ag = @($zs | Where-Object { "$($_.ZoneType)" -eq 'Primary' })
            if ($ag.Count) {
                [void]$sb.Append((H3 (T 'Dns_Aging_H')))
                [void]$sb.Append((DataTbl 'Dns_Aging_Cols' @(2800, 900, 1700, 1700, 1970) @($ag | Sort-Object Lookup, Zone | ForEach-Object { , @("$($_.Zone)", (YN $_.AgingEnabled), "$($_.NoRefreshInterval)", "$($_.RefreshInterval)", "$($_.ScavengeServers)") }) 'DnsZones'))
            }
            $fw = @(& $of $dnsFwd)
            [void]$sb.Append((H3 (T 'Dns_Fwd_H')))
            if ($fw.Count) { [void]$sb.Append((DataTbl 'Dns_Fwd_Cols' @(1300, 2400, 3000, 1000, 1370) @($fw | Sort-Object Type, Zone | ForEach-Object { , @($(if ("$($_.Type)" -eq 'Server') { T 'Dns_Fwd_Server' } else { T 'Dns_Fwd_Conditional' }), "$($_.Zone)", "$($_.Addresses)", "$($_.TimeoutSeconds)", "$($_.ReplicationScope)") }) 'DnsForwarders')) }
            else { [void]$sb.Append((Par (T 'Dns_Fwd_None'))) }
        }
        [void]$sb.Append((PageBreak))
    }

    # ================= AD FS =================
    if ($hasAdfs) {
        [void]$sb.Append((H1 (T 'Part_Adfs')))
        [void]$sb.Append((Par (T 'Adfs_intro')))
        foreach ($farm in @($adfs | Group-Object FederationServiceName)) {
            $f = @($farm.Group)[0]
            $farmServers = @($farm.Group | ForEach-Object { "$($_.ComputerName)" })
            $inFarm = { param($set) @($set | Where-Object { $farmServers -contains "$($_.ComputerName)" }) }
            $first = { param($set) $g = @(& $inFarm $set); if ($g.Count) { @($g | Where-Object { "$($_.ComputerName)" -eq "$($g[0].ComputerName)" }) } else { @() } }
            [void]$sb.Append((H2 "$($f.FederationServiceName)"))
            [void]$sb.Append((Pairs @(
                        (T 'Adfs_K_Name'), "$($f.FederationServiceName)", (T 'Adfs_K_Display'), "$($f.DisplayName)", (T 'Adfs_K_Id'), "$($f.Identifier)", (T 'Adfs_K_Level'), "$($f.FarmBehaviorLevel)",
                        (T 'Adfs_K_Account'), "$($f.ServiceAccount)", (T 'Adfs_K_Ports'), "$($f.HttpsPort) / $($f.HttpPort)", (T 'Adfs_K_Rollover'), (YN $f.AutoCertificateRollover), (T 'Adfs_K_Lockout'), "$(YN $f.ExtranetLockoutEnabled)$(if ("$($f.ExtranetLockoutEnabled)" -eq 'True') { " ($($f.ExtranetLockoutThreshold))" })",
                        (T 'Adfs_K_Idp'), (YN $f.IdpInitiatedSignonPage), (T 'Adfs_K_Sso'), "$($f.SsoLifetimeMinutes)", (T 'Adfs_K_Audit'), "$($f.AuditLevel)", (T 'Srv_K_OS'), "$($f.OperatingSystem)"
                    )))
            $nodes = @(& $first $adfsNodes)
            [void]$sb.Append((H3 (T 'Adfs_Nodes_H')))
            if ($nodes.Count) { [void]$sb.Append((DataTbl 'Adfs_Nodes_Cols' @(4200, 2000, 2870) @($nodes | ForEach-Object { , @($_.Server, $_.BehaviorLevel, $_.LastHeartbeat) }) 'AdfsNodes')) }
            else { [void]$sb.Append((Par ($farmServers -join ', '))) }
            [void]$sb.Append((H3 (T 'Adfs_Cert_H')))
            [void]$sb.Append((DataTbl 'Adfs_Cert_Cols' @(1900, 900, 3270, 1500, 1500) @(& $first $adfsCerts | ForEach-Object { , @($_.CertificateType, (YN $_.IsPrimary), $_.Subject, $_.NotBefore, $_.NotAfter) }) 'AdfsCertificates'))
            $rp = @(& $first $rps)
            [void]$sb.Append((H3 (T 'Adfs_Rp_H')))
            [void]$sb.Append((Par ((T 'Adfs_Rp_p') -f $rp.Count, @($rp | Where-Object { "$($_.Enabled)" -eq 'True' }).Count)))
            [void]$sb.Append((DataTbl 'Adfs_Rp_Cols' @(2400, 900, 2000, 3070, 700) @($rp | Sort-Object Name | ForEach-Object { , @($_.Name, (YN $_.Enabled), $_.AccessControlPolicy, $_.Identifier, $_.IssuanceTransformRules) }) 'AdfsRelyingParties'))
            [void]$sb.Append((H3 (T 'Adfs_Cp_H')))
            [void]$sb.Append((DataTbl 'Adfs_Cp_Cols' @(3000, 1000, 5070) @(& $first $cps | ForEach-Object { , @($_.Name, (YN $_.Enabled), $_.Identifier) }) 'AdfsClaimsProviders'))
            [void]$sb.Append((H3 (T 'Adfs_Ep_H')))
            [void]$sb.Append((DataTbl 'Adfs_Ep_Cols' @(5070, 2500, 1500) @(& $first $eps | Sort-Object AddressPath | ForEach-Object { , @($_.AddressPath, $_.Protocol, (YN $_.Proxy)) }) 'AdfsEndpoints'))
        }
        [void]$sb.Append((PageBreak))
    }

    # ================= IIS =================
    if ($hasIis) {
        [void]$sb.Append((H1 (T 'Part_Iis')))
        [void]$sb.Append((Par (T 'Iis_intro')))
        foreach ($s in @($iisSrv | Sort-Object ComputerName)) {
            $cn = "$($s.ComputerName)"
            $of = { param($set) @($set | Where-Object { "$($_.ComputerName)" -eq $cn }) }
            [void]$sb.Append((H2 $cn))
            [void]$sb.Append((Pairs @(
                        (T 'Iis_K_Version'), "$($s.IisVersion)", (T 'Iis_K_Sites'), "$($s.Sites)", (T 'Iis_K_Pools'), "$($s.ApplicationPools)", (T 'Iis_K_Apps'), "$($s.Applications)",
                        (T 'Iis_K_Log'), "$($s.DefaultLogFolder)"
                    )))
            [void]$sb.Append((H3 (T 'Iis_Sites_H')))
            if ("$($s.StateRead)" -ne 'True') { [void]$sb.Append((Grey (T 'Iis_StateUnknown'))) }
            [void]$sb.Append((DataTbl 'Iis_Sites_Cols' @(1700, 900, 1500, 2500, 2470) @(& $of $iisSites | Sort-Object Id | ForEach-Object { , @($_.Site, $_.State, $_.ApplicationPool, $_.PhysicalPath, $_.Bindings) }) 'IisSites'))
            [void]$sb.Append((H3 (T 'Iis_Bind_H')))
            [void]$sb.Append((DataTbl 'Iis_Bind_Cols' @(1500, 800, 900, 600, 1700, 2170, 1400) @(& $of $iisBind | ForEach-Object { , @($_.Site, $_.Protocol, $_.IPAddress, $_.Port, $_.HostName, $_.CertificateSubject, $_.CertificateNotAfter) }) 'IisBindings'))
            [void]$sb.Append((H3 (T 'Iis_Pool_H')))
            [void]$sb.Append((DataTbl 'Iis_Pool_Cols' @(1800, 900, 1100, 1800, 1100, 2370) @(& $of $iisPools | Sort-Object ApplicationPool | ForEach-Object { , @($_.ApplicationPool, $_.RuntimeVersion, $_.PipelineMode, $(if ("$($_.UserName)") { "$($_.Identity) ($($_.UserName))" } else { $_.Identity }), $_.StartMode, $_.Sites) }) 'IisAppPools'))
            $apps = @(& $of $iisApps | Where-Object { "$($_.Application)" -ne '/' -or "$($_.VirtualDirectory)" -ne '/' })
            [void]$sb.Append((H3 (T 'Iis_App_H')))
            if ($apps.Count) { [void]$sb.Append((DataTbl 'Iis_App_Cols' @(1600, 1700, 1500, 2700, 1570) @($apps | ForEach-Object { , @($_.Site, $_.Application, $_.VirtualDirectory, $_.PhysicalPath, $_.ApplicationPool) }) 'IisApplications')) }
            else { [void]$sb.Append((Par (T 'Iis_App_None'))) }
        }
    }

    # ================= Web Application Proxy =================
    if ($hasWap) {
        [void]$sb.Append((PageBreak))
        [void]$sb.Append((H1 (T 'Part_Wap')))
        [void]$sb.Append((Par (T 'Wap_intro')))
        [void]$sb.Append((H2 (T 'Wap_Srv_H')))
        [void]$sb.Append((DataTbl 'Wap_Srv_Cols' @(1700, 3000, 2600, 1770) @($wapSrv | Sort-Object ComputerName | ForEach-Object { , @($_.ComputerName, $_.AdfsUrl, $_.ConnectedServers, $_.OperatingSystem) }) 'WapServers'))
        [void]$sb.Append((H2 (T 'Wap_App_H')))
        [void]$sb.Append((DataTbl 'Wap_App_Cols' @(1700, 2300, 2300, 1100, 1670) @($wapApps | Sort-Object Name -Unique | ForEach-Object { , @($_.Name, $_.ExternalUrl, $_.BackendServerUrl, $_.PreAuthentication, $_.AdfsRelyingParty) }) 'WapApplications'))
        [void]$sb.Append((H3 (T 'Wap_Cert_H')))
        [void]$sb.Append((DataTbl 'Wap_Cert_Cols' @(2000, 2600, 3000, 1470) @($wapApps | Sort-Object Name -Unique | ForEach-Object { , @($_.Name, $_.ExternalUrl, $_.CertificateSubject, $_.CertificateNotAfter) }) 'WapApplications'))
    }

    # ================= SharePoint Server =================
    if ($hasSp) {
        [void]$sb.Append((H1 (T 'Part_SharePoint')))
        [void]$sb.Append((Par (T 'Sp_intro')))
        [void]$sb.Append((H2 (T 'Sp_Farm_H')))
        [void]$sb.Append((Pairs @((T 'Sp_K_Build'), "$($spFarm.BuildVersion)", (T 'Sp_K_ConfigDb'), "$($spFarm.ConfigurationDatabase)", (T 'Sp_K_DbServer'), "$($spFarm.DatabaseServer)", (T 'Sp_K_ReadFrom'), "$($spFarm.ComputerName)")))
        [void]$sb.Append((H2 (T 'Sp_Srv_H')))
        [void]$sb.Append((DataTbl 'Sp_Srv_Cols' @(3000, 2500, 1800, 1770) @($spServers | Sort-Object Server | ForEach-Object { , @($_.Server, $_.Role, $_.Status, (YN $_.CompliantWithMinRole)) }) 'SPServers'))
        [void]$sb.Append((H2 (T 'Sp_Web_H')))
        [void]$sb.Append((DataTbl 'Sp_Web_Cols' @(2000, 2600, 1900, 1100, 1470) @($spWeb | Sort-Object Url | ForEach-Object { , @($_.WebApplication, $_.Url, "$($_.ApplicationPool) ($($_.PoolAccount))", (YN $_.ClaimsBased), $_.ContentDatabases) }) 'SPWebApplications'))
        [void]$sb.Append((H3 (T 'Sp_Aam_H')))
        [void]$sb.Append((DataTbl 'Sp_Aam_Cols' @(3600, 1400, 4070) @($spAam | ForEach-Object { , @($_.IncomingUrl, $_.Zone, $_.PublicUrl) }) 'SPAlternateUrls'))
        [void]$sb.Append((H2 (T 'Sp_Db_H')))
        [void]$sb.Append((DataTbl 'Sp_Db_Cols' @(2600, 2000, 2200, 900, 1370) @($spDbs | Sort-Object Database | ForEach-Object { , @($_.Database, $_.Server, $_.WebApplication, $_.Sites, $_.SizeGB) }) 'SPContentDatabases'))
        [void]$sb.Append((H2 (T 'Sp_Site_H')))
        [void]$sb.Append((DataTbl 'Sp_Site_Cols' @(3300, 2000, 1900, 800, 1070) @($spSites | Sort-Object Url | ForEach-Object { , @($_.Url, $_.Owner, $_.ContentDatabase, $_.SizeGB, $_.LastModified) }) 'SPSites' 300))
        [void]$sb.Append((H2 (T 'Sp_Sa_H')))
        [void]$sb.Append((DataTbl 'Sp_Sa_Cols' @(3200, 3000, 1000, 1870) @($spSa | Sort-Object ServiceApplication | ForEach-Object { , @($_.ServiceApplication, $_.Type, $_.Status, $_.ApplicationPool) }) 'SPServiceApplications'))
        [void]$sb.Append((H3 (T 'Sp_Si_H')))
        [void]$sb.Append((DataTbl 'Sp_Si_Cols' @(5000, 4070) @($spSi | Group-Object Service | Sort-Object Name | ForEach-Object { , @($_.Name, (($_.Group | ForEach-Object { "$($_.Server)" } | Sort-Object -Unique) -join ', ')) }) 'SPServiceInstances'))
        [void]$sb.Append((H2 (T 'Sp_Sol_H')))
        [void]$sb.Append((DataTbl 'Sp_Sol_Cols' @(3500, 1000, 4570) @($spSol | Sort-Object Solution | ForEach-Object { , @($_.Solution, (YN $_.Deployed), $_.DeployedTo) }) 'SPSolutions'))
        [void]$sb.Append((H2 (T 'Sp_Acc_H')))
        [void]$sb.Append((DataTbl 'Sp_Acc_Cols' @(4500, 2000, 2570) @($spAcc | Sort-Object Account | ForEach-Object { , @($_.Account, (YN $_.AutomaticChange), $_.PasswordExpiration) }) 'SPManagedAccounts'))
    }

    # ---- document parts ----
    $sectPr = "<w:sectPr><w:footerReference w:type='default' r:id='rId3'/><w:pgSz w:w='11906' w:h='16838'/><w:pgMar w:top='1417' w:right='1417' w:bottom='1417' w:left='1417' w:header='708' w:footer='708' w:gutter='0'/><w:titlePg/></w:sectPr>"
    $documentXml = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:document xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><w:body>$($sb.ToString())$sectPr</w:body></w:document>"
    $pageField = "<w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r><w:r><w:t xml:space='preserve'> (</w:t></w:r><w:r><w:fldChar w:fldCharType='begin'/></w:r><w:r><w:instrText xml:space='preserve'> NUMPAGES </w:instrText></w:r><w:r><w:fldChar w:fldCharType='end'/></w:r><w:r><w:t>)</w:t></w:r></w:p>"
    function FtrCell($w, $text, $bold) {
        $rpr = if ($bold) { "<w:rPr><w:b/><w:sz w:val='16'/></w:rPr>" } else { "<w:rPr><w:sz w:val='16'/></w:rPr>" }
        "<w:tc><w:tcPr><w:tcW w:w='$w' w:type='dxa'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr><w:r>$rpr<w:t xml:space='preserve'>$(XmlEsc "$text")</w:t></w:r></w:p></w:tc>"
    }
    $fw = @(2400, 2400, 1500, 1000, 1700)
    $ftrHead = '<w:tr>' + (FtrCell $fw[0] 'Prepared by' $true) + (FtrCell $fw[1] 'Document ID' $true) + (FtrCell $fw[2] 'Date' $true) + (FtrCell $fw[3] 'Version' $true) + (FtrCell $fw[4] 'Page' $true) + '</w:tr>'
    $ftrVal = '<w:tr>' + (FtrCell $fw[0] $author $false) + (FtrCell $fw[1] $docId $false) + (FtrCell $fw[2] $today $false) + (FtrCell $fw[3] $version $false) + "<w:tc><w:tcPr><w:tcW w:w='$($fw[4])' w:type='dxa'/></w:tcPr>$pageField</w:tc>" + '</w:tr>'
    $restW = $fw[1] + $fw[2] + $fw[3] + $fw[4]
    $ftrClass = '<w:tr>' + (FtrCell $fw[0] (T 'Cover_Class') $true) + "<w:tc><w:tcPr><w:tcW w:w='$restW' w:type='dxa'/><w:gridSpan w:val='4'/></w:tcPr><w:p><w:pPr><w:spacing w:after='0'/></w:pPr></w:p></w:tc>" + '</w:tr>'
    $ftrGrid = ($fw | ForEach-Object { "<w:gridCol w:w='$_'/>" }) -join ''
    $footerXml = "<?xml version=`"1.0`" encoding=`"UTF-8`" standalone=`"yes`"?>`n<w:ftr xmlns:w=`"http://schemas.openxmlformats.org/wordprocessingml/2006/main`" xmlns:r=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships`"><w:tbl><w:tblPr><w:tblW w:w='9000' w:type='dxa'/><w:tblBorders><w:top w:val='single' w:sz='4' w:color='BFBFBF'/><w:bottom w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideH w:val='single' w:sz='4' w:color='BFBFBF'/><w:insideV w:val='single' w:sz='4' w:color='BFBFBF'/></w:tblBorders></w:tblPr><w:tblGrid>$ftrGrid</w:tblGrid>$ftrHead$ftrVal$ftrClass</w:tbl></w:ftr>"
    $contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Default Extension="jpg" ContentType="image/jpeg"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/><Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/><Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'
    $relsRoot = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>'
    $imgRels = ($images | ForEach-Object { "<Relationship Id=`"$($_.Rel)`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/image`" Target=`"media/$($_.Media)`"/>" }) -join ''
    $relsDoc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/><Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer" Target="footer1.xml"/><Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>' + $imgRels + '</Relationships>'
    $settingsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:updateFields w:val="true"/></w:settings>'
    $langTag = if ($lang -eq 'en') { 'en-GB' } else { 'sv-SE' }
    $stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/><w:lang w:val="' + $langTag + '"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr><w:pBdr><w:bottom w:val="single" w:sz="12" w:space="4" w:color="6AA84F"/></w:pBdr></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/><w:numPr><w:ilvl w:val="1"/><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/><w:sz w:val="26"/><w:szCs w:val="26"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="Heading3"><w:name w:val="heading 3"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="200" w:after="80"/><w:outlineLvl w:val="2"/><w:numPr><w:ilvl w:val="2"/><w:numId w:val="1"/></w:numPr></w:pPr><w:rPr><w:b/><w:sz w:val="24"/><w:szCs w:val="24"/><w:color w:val="404040"/></w:rPr></w:style><w:style w:type="paragraph" w:styleId="TOCHeading"><w:name w:val="TOC Heading"/><w:basedOn w:val="Heading1"/><w:next w:val="Normal"/><w:pPr><w:outlineLvl w:val="9"/><w:numPr><w:numId w:val="0"/></w:numPr></w:pPr></w:style></w:styles>'
    $numberingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`n" + '<w:numbering xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="multilevel"/><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl><w:lvl w:ilvl="1"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl><w:lvl w:ilvl="2"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1.%2.%3"/><w:lvlJc w:val="left"/><w:suff w:val="space"/><w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'

    # check the XML before it is written
    foreach ($part in @(@('document.xml', $documentXml), @('footer1.xml', $footerXml), @('styles.xml', $stylesXml))) {
        try { [void][xml]$part[1] } catch { throw "The Word part $($part[0]) is not valid XML: $(Get-AutodocErrorDetail $_)" }
    }

    $tmp = Join-Path ([System.IO.Path]::GetTempPath()) ("onprem_" + [guid]::NewGuid().ToString('N'))
    try {
        foreach ($dir in @('_rels', 'word', (Join-Path 'word' '_rels'), (Join-Path 'word' 'media'))) { New-Item -ItemType Directory -Path (Join-Path $tmp $dir) -Force | Out-Null }
        $utf8 = [System.Text.UTF8Encoding]::new($false)
        $write = { param($rel, $text) [System.IO.File]::WriteAllText((Join-Path $tmp $rel), $text, $utf8) }
        & $write '[Content_Types].xml' $contentTypes
        & $write (Join-Path '_rels' '.rels') $relsRoot
        & $write (Join-Path 'word' 'document.xml') $documentXml
        & $write (Join-Path 'word' 'styles.xml') $stylesXml
        & $write (Join-Path 'word' 'settings.xml') $settingsXml
        & $write (Join-Path 'word' 'numbering.xml') $numberingXml
        & $write (Join-Path 'word' 'footer1.xml') $footerXml
        & $write (Join-Path (Join-Path 'word' '_rels') 'document.xml.rels') $relsDoc
        foreach ($im in $images) { Copy-Item -LiteralPath $im.Path -Destination (Join-Path (Join-Path (Join-Path $tmp 'word') 'media') $im.Media) -Force }
        if (-not $images.Count) { Remove-Item -LiteralPath (Join-Path (Join-Path $tmp 'word') 'media') -Force }

        $wordDir = Join-Path (Join-Path $src 'Report') 'word'
        if (-not (Test-Path $wordDir)) { New-Item -ItemType Directory -Path $wordDir -Force | Out-Null }
        $out = Join-Path $wordDir "$docId $(Get-Date -Format 'yyyy-MM-dd_HH.mm.ss').docx"
        if (Test-Path $out) { Remove-Item -LiteralPath $out -Force }
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        [System.IO.Compression.ZipFile]::CreateFromDirectory($tmp, $out)
    }
    finally { if (Test-Path $tmp) { Remove-Item -LiteralPath $tmp -Recurse -Force } }
    Write-Host "  Word report: $out" -ForegroundColor DarkGreen
    $out
}
