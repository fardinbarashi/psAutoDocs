function Show-CollectorPicker {
    <#
        Shows the Autodoc window (layout in Config\CollectorPicker.xaml). The
        window stays open after a run, so several actions can be done in one
        session; close it with Close or the window X.

        Left menu: Start; Collect data › Entra ID, On-premises; Generate
        documents; Tools, History, Settings. The page decides the request
        passed to -OnRun:
          Collect data › On-premises -> @{ Action='CollectOnPrem'; Parts=@(...); servers...; WordLanguage }
          Start › Microsoft Graph › Connect -> @{ Action='Connect' }
          Collect data › Entra ID         -> @{ Action='Collect'; Collectors=@(...); Formats=@(...) }
          Generate documents              -> @{ Action='ReportDocs'; Formats=@(ticked); SourceFolder=... }
          Tools                           -> @{ Action='UpdatePowerShell' } or @{ Action='InstallModules' }

        While a run is going the window shows the Running page: one row per
        step (taken from the section headers the run writes), a progress bar,
        elapsed time and the log. The output is still written to the
        PowerShell window and the transcript as before. The work runs on the
        UI thread; the window is redrawn between output lines, so Cancel takes
        effect at the next line the run writes.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]$Registry,
        [Parameter(Mandatory)][scriptblock]$OnRun,
        [string]$ExportsRoot,
        [string]$XamlPath
    )

    Add-Type -AssemblyName PresentationFramework

    # A long Graph call keeps the window busy without redrawing. Windows then marks it "Not responding"
    # and offers to close the program, which ends the run; with ghosting off the window just waits.
    try {
        if (-not ('AutodocNativeWindow' -as [type])) {
            Add-Type -Namespace '' -Name 'AutodocNativeWindow' -MemberDefinition '[DllImport("user32.dll")] public static extern void DisableProcessWindowsGhosting();' -ErrorAction Stop
        }
        [AutodocNativeWindow]::DisableProcessWindowsGhosting()
    } catch { }

    # The window belongs to the whole application, so the layout lives in the
    # project root's Config folder: three levels up from Entra\Functions\GUI.
    $entraRoot   = Split-Path (Split-Path $PSScriptRoot)
    $projectRoot = Split-Path $entraRoot
    if (-not $XamlPath) { $XamlPath = Join-Path $projectRoot 'Config\CollectorPicker.xaml' }
    if (-not (Test-Path $XamlPath)) { throw "XAML layout not found: $XamlPath" }

    [xml]$xaml = Get-Content -Path $XamlPath -Raw -Encoding UTF8   # Windows PowerShell 5.1 would read it as ANSI
    $window = [Windows.Markup.XamlReader]::Load((New-Object System.Xml.XmlNodeReader $xaml))

    $ui = @{}
    foreach ($n in @('NavStart', 'NavEntra', 'NavOnPrem', 'NavGenerate', 'NavTools', 'NavHistory', 'NavSettings',
            'ConnTenant', 'ConnDomain', 'ConnStatus', 'BtnDisconnect', 'Crumb', 'PageTitle', 'PageTabs', 'PageTabsLine', 'TabDownload', 'TabGenerate',
            'SideColumn', 'SidePanel', 'PageStart', 'PageEntraDownload', 'PageEntraGenerate', 'PageOnPrem', 'PageTools', 'PageHistory', 'PageSettings', 'PageRunning',
            'StepDownload', 'StepGenerate', 'GraphState', 'BtnGraphConnect', 'BtnGraphDisconnect', 'LatestTitle', 'LatestMeta', 'LatestKpis', 'LatestEmpty', 'StartExports', 'BtnShowHistory',
            'BtnAll', 'BtnNone', 'BtnQuick', 'SearchBox', 'SearchHint', 'CollectorGroups',
            'OnPremAD', 'OnPremServer', 'OnPremDhcp', 'OnPremDns', 'OnPremAdfs', 'OnPremIis', 'OnPremWap', 'OnPremSharePoint', 'OnPremAdServer', 'OnPremServers', 'OnPremDhcpServers', 'OnPremDnsServers', 'OnPremAdfsServers', 'OnPremIisServers', 'OnPremWapServers', 'OnPremSharePointServer', 'OnPremResult',
            'GenSecEntra', 'GenSecOnPrem', 'TileExcelHint', 'TileSvgHint', 'TileHtmlHint', 'TileWordHint', 'GenAreaCard', 'GenAreaAD', 'GenAreaServers', 'GenAreaSharePoint', 'GenAreaHint',
            'DocExcel', 'DocSvg', 'DocHtml', 'DocWord', 'WordLanguage', 'WordCompanyLogo', 'BtnCompanyLogo', 'WordClientLogo', 'BtnClientLogo',
            'PsSession', 'PsInstalled', 'PsLatest', 'PsWinget', 'PsHint', 'BtnPsCheck', 'BtnPsUpdate', 'BtnModCheck', 'ModSummary', 'ToolModules', 'BtnModInstall', 'SetModules',
            'HistoryExports', 'HistoryLogs', 'BtnOpenLogs', 'SetExports', 'SetConfig', 'SetTemplates', 'BtnOpenExports', 'BtnOpenConfig', 'BtnOpenTemplates', 'SetScopes', 'SetAbout',
            'RunTitle', 'RunElapsed', 'RunProgress', 'RunSteps', 'RunLog', 'BtnCopyLog', 'BtnOpenOutput',
            'SideSummary', 'SumSelected', 'SumSlow', 'SumP1', 'SideFormats', 'ExportCsv', 'ExportExcel', 'ExportJson',
            'SideSource', 'SourceLabel', 'SourceFolders', 'SourceHint', 'BtnReloadSource', 'BtnBrowse',
            'SideFiles', 'FilesPreview', 'StatusText', 'BtnCancel', 'BtnRun')) {
        $ui[$n] = $window.FindName($n)
    }
    $bc = [System.Windows.Media.BrushConverter]::new()
    $brush = { param($hex) $bc.ConvertFromString($hex) }
    $vis = { param($b) if ($b) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed } }
    $settingsData = Get-Variable -Name Settings -ValueOnly -ErrorAction SilentlyContinue
    $logsDir = Join-Path $entraRoot 'files\logs'
    $state = @{ Product = 'Start'; Tab = 'Download'; Running = $false; Cancel = $false; LastPage = 'Entra'; OutputFolder = $null; Pressed = $null; RunGuardUntil = $null; GenSection = 'Entra' }

    # ------------------------------------------------------------------
    # small builders for rows made in code
    # ------------------------------------------------------------------
    $newText = {
        param([string]$text, [double]$size = 13, [string]$color = '#1B1F24', [switch]$Bold)
        $t = New-Object System.Windows.Controls.TextBlock
        $t.Text = $text; $t.FontSize = $size; $t.Foreground = & $brush $color
        if ($Bold) { $t.FontWeight = [System.Windows.FontWeights]::SemiBold }
        $t.TextTrimming = [System.Windows.TextTrimming]::CharacterEllipsis
        $t.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $t
    }
    $newBadge = {
        param([string]$text, [string]$back, [string]$fore)
        $b = New-Object System.Windows.Controls.Border
        $b.Background = & $brush $back; $b.CornerRadius = [System.Windows.CornerRadius]::new(9)
        $b.Padding = [System.Windows.Thickness]::new(7, 1, 7, 1); $b.Margin = [System.Windows.Thickness]::new(8, 0, 0, 0)
        $b.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $b.Child = & $newText $text 10 $fore -Bold
        $b
    }
    $newLink = {
        param([string]$text, [scriptblock]$onClick)
        $btn = New-Object System.Windows.Controls.Button
        $btn.Content = $text; $btn.Style = $window.FindResource('LinkButton')
        $btn.Add_Click($onClick)
        $btn
    }
    # one row: name (bold), meta, and an action link on the right
    $newListRow = {
        param([string]$name, [string]$meta, [string]$linkText, [scriptblock]$onClick, $tag)
        $row = New-Object System.Windows.Controls.DockPanel
        $row.Margin = [System.Windows.Thickness]::new(0, 0, 0, 0)
        $line = New-Object System.Windows.Controls.Border
        $line.BorderBrush = & $brush '#F0F2F5'; $line.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, 1)
        $line.Padding = [System.Windows.Thickness]::new(0, 8, 0, 8)
        if ($linkText) {
            $l = & $newLink $linkText $onClick; $l.Tag = $tag
            [System.Windows.Controls.DockPanel]::SetDock($l, [System.Windows.Controls.Dock]::Right)
            $l.Margin = [System.Windows.Thickness]::new(16, 0, 0, 0); [void]$row.Children.Add($l)
        }
        if ($meta) {
            $m = & $newText $meta 12 '#5B6472'
            [System.Windows.Controls.DockPanel]::SetDock($m, [System.Windows.Controls.Dock]::Right)
            [void]$row.Children.Add($m)
        }
        [void]$row.Children.Add((& $newText $name 13 '#1B1F24' -Bold))
        $line.Child = $row
        $line
    }
    $openPath = { param($p) if ($p -and (Test-Path $p)) { try { Invoke-Item -LiteralPath $p } catch { $ui.StatusText.Text = "Couldn't open $p" } } }

    # ------------------------------------------------------------------
    # exports: list, light-weight facts for the start page
    # ------------------------------------------------------------------
    $getExports = {
        if (-not $ExportsRoot -or -not (Test-Path $ExportsRoot)) { return @() }
        @(Get-ChildItem -Path $ExportsRoot -Directory | Sort-Object LastWriteTime -Descending)
    }
    # on-premises exports live next to Entra: <root>\OnPrem\files\exports
    $onPremExports = if ($ExportsRoot) { Join-Path (Split-Path (Split-Path (Split-Path $ExportsRoot))) 'OnPrem\files\exports' } else { '' }
    $getOnPremExports = {
        if (-not $onPremExports -or -not (Test-Path $onPremExports)) { return @() }
        @(Get-ChildItem -Path $onPremExports -Directory | Sort-Object LastWriteTime -Descending)
    }
    $exportInfo = {
        param($folder)
        $raw = Join-Path $folder.FullName 'rawDataJson'
        $files = @(Get-ChildItem -Path $raw -Filter '*.json' -ErrorAction SilentlyContinue)
        $tenant = $null
        $tf = $files | Where-Object { $_.Name -like 'TenantInformation 2*' } | Select-Object -First 1
        if ($tf) { try { $tenant = @(Get-Content -LiteralPath $tf.FullName -Raw -Encoding UTF8 | ConvertFrom-Json)[0] } catch { } }
        [pscustomobject]@{ Folder = $folder; Datasets = $files.Count; Tenant = $tenant; When = $folder.LastWriteTime }
    }

    # ------------------------------------------------------------------
    # source folder list (Generate documents)
    # ------------------------------------------------------------------
    $sourceList = $ui.SourceFolders
    $populateSource = {
        param([switch]$SelectNewest)
        $prev = if ($sourceList.SelectedItem) { "$($sourceList.SelectedItem.Tag)" } else { '' }
        $sourceList.Items.Clear()
        $kind = if ($state.GenSection -eq 'OnPrem') { 'On-premises' } else { 'Entra ID' }
        foreach ($f in $(if ($state.GenSection -eq 'OnPrem') { & $getOnPremExports } else { & $getExports })) {
            $item = New-Object System.Windows.Controls.ListBoxItem
            $item.Tag = $f.FullName
            $item.Padding = [System.Windows.Thickness]::new(8, 6, 8, 6)
            $sp = New-Object System.Windows.Controls.StackPanel
            [void]$sp.Children.Add((& $newText $f.Name 13 '#1B1F24' -Bold))
            $n = @(Get-ChildItem -Path (Join-Path $f.FullName 'rawDataJson') -Filter '*.json' -ErrorAction SilentlyContinue).Count
            [void]$sp.Children.Add((& $newText "$kind · $($f.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) · $n datasets" 11 '#5B6472'))
            $item.Content = $sp
            [void]$sourceList.Items.Add($item)
        }
        if ($sourceList.Items.Count) {
            $pick = $null
            if (-not $SelectNewest -and $prev) { $pick = @($sourceList.Items | Where-Object { "$($_.Tag)" -eq $prev }) | Select-Object -First 1 }
            if ($pick) { $sourceList.SelectedItem = $pick } else { $sourceList.SelectedIndex = 0 }
        }
    }
    $chosenSource = { if ($sourceList.SelectedItem) { "$($sourceList.SelectedItem.Tag)" } else { $null } }

    $ui.BtnReloadSource.Add_Click({ & $populateSource })
    $ui.BtnBrowse.Add_Click({
        Add-Type -AssemblyName System.Windows.Forms
        $dialog = New-Object System.Windows.Forms.FolderBrowserDialog
        $dialog.Description = 'Select the export folder'
        if ($ExportsRoot -and (Test-Path $ExportsRoot)) { $dialog.SelectedPath = $ExportsRoot }
        if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) {
            $picked = $dialog.SelectedPath
            $item = New-Object System.Windows.Controls.ListBoxItem
            $item.Tag = $picked; $item.Padding = [System.Windows.Thickness]::new(8, 6, 8, 6)
            $item.Content = & $newText (Split-Path $picked -Leaf) 13 '#1B1F24' -Bold
            $item.ToolTip = $picked
            $sourceList.Items.Insert(0, $item); $sourceList.SelectedIndex = 0
        }
    })

    # ------------------------------------------------------------------
    # connection status (bottom left)
    # ------------------------------------------------------------------
    $updateConnection = {
        $ctx = $null
        # only when the run has loaded the Graph module: calling Get-MgContext before that would auto-load the
        # newest Microsoft.Graph.Authentication, and the pinned Graph modules then fail to load their assembly
        if (Get-Module -Name Microsoft.Graph.Authentication) { try { $ctx = Get-MgContext } catch { } }
        $latest = & $getExports | Select-Object -First 1
        $info = if ($latest) { & $exportInfo $latest } else { $null }
        if ($info -and $info.Tenant) {
            $ui.ConnTenant.Text = "$($info.Tenant.TenantName)"
            $ui.ConnDomain.Text = "$($info.Tenant.PrimaryDomain)"
        }
        if ($ctx -and $ctx.Account) {
            if (-not ($info -and $info.Tenant -and "$($info.Tenant.TenantId)" -eq "$($ctx.TenantId)")) { $ui.ConnTenant.Text = 'Signed-in tenant'; $ui.ConnDomain.Text = "$($ctx.TenantId)" }
            $ui.ConnStatus.Text = "● Connected · $($ctx.Account)"
            $ui.ConnStatus.Foreground = & $brush '#7FD1A3'
            $ui.BtnDisconnect.Visibility = & $vis $true
            $ui.GraphState.Text = "Connected to $(if ($info -and $info.Tenant -and "$($info.Tenant.TenantId)" -eq "$($ctx.TenantId)") { "$($info.Tenant.TenantName)" } else { "tenant $($ctx.TenantId)" }) as $($ctx.Account). Download data uses this sign-in."
            $ui.GraphState.ToolTip = $ui.GraphState.Text
        }
        else {
            $ui.ConnStatus.Text = '○ Not connected'
            $ui.ConnStatus.Foreground = & $brush '#A9C4E6'
            $ui.BtnDisconnect.Visibility = & $vis $false
            $ui.GraphState.Text = 'Not connected. Connect now, or Download data signs in when it starts.'
            $ui.GraphState.ToolTip = $null
        }
        $ui.ConnStatus.ToolTip = $ui.GraphState.Text
        $ui.BtnGraphConnect.IsEnabled = -not ($ctx -and $ctx.Account) -and -not $state.Running
        $ui.BtnGraphDisconnect.IsEnabled = [bool]($ctx -and $ctx.Account) -and -not $state.Running
    }
    # sign out: from the Start page or the link bottom left; written to the window and the terminal
    $disconnectGraph = {
        if ($state.Running) { return }
        $msg = $null
        try {
            if (-not (Get-Module -Name Microsoft.Graph.Authentication)) { $msg = 'Not signed in to Microsoft Graph.' }
            else {
                $ctx = Get-MgContext -ErrorAction Stop
                if (-not ($ctx -and $ctx.Account)) { $msg = 'Not signed in to Microsoft Graph.' }
                else {
                    Disconnect-MgGraph -ErrorAction Stop | Out-Null
                    $msg = "Signed out of Microsoft Graph ($($ctx.Account)). The next sign-in lets you pick the tenant."
                }
            }
            Write-Host $msg -ForegroundColor DarkGreen
        }
        catch {
            $msg = "Signing out of Microsoft Graph failed: $(Get-AutodocErrorDetail $_)"
            Write-Host "ERROR: $msg" -ForegroundColor Red
        }
        $ui.StatusText.Text = $msg
        & $updateConnection
    }
    $ui.BtnDisconnect.Add_Click({ & $disconnectGraph })
    $ui.BtnGraphDisconnect.Add_Click({ & $disconnectGraph })
    $ui.BtnGraphConnect.Add_Click({
        if ($state.Running) { return }
        & $runRequest ([pscustomobject]@{ Action = 'Connect' }) 'Microsoft Graph · connect'
    })

    # ------------------------------------------------------------------
    # Start page
    # ------------------------------------------------------------------
    $refreshStart = {
        $exports = @(& $getExports)
        $ui.LatestKpis.Children.Clear(); $ui.StartExports.Children.Clear()
        if (-not $exports.Count) {
            $ui.LatestTitle.Text = 'Latest export'; $ui.LatestMeta.Text = ''
            $ui.LatestEmpty.Visibility = & $vis $true
        }
        else {
            $ui.LatestEmpty.Visibility = & $vis $false
            $info = & $exportInfo $exports[0]
            $ui.LatestTitle.Text = if ($info.Tenant) { "Latest export · $($info.Tenant.TenantName)" } else { 'Latest export' }
            $ui.LatestMeta.Text = "$($exports[0].Name) · $($info.When.ToString('yyyy-MM-dd HH:mm')) · $($info.Datasets) datasets"
            $kp = @()
            if ($info.Tenant) {
                foreach ($k in @(@('Users', 'Users'), @('Groups', 'Groups'), @('App registrations', 'AppRegistrations'), @('Devices', 'Devices'))) {
                    $v = "$($info.Tenant.($k[1]))"; $nv = 0
                    if ([int]::TryParse($v, [ref]$nv)) { $v = $nv.ToString('N0', [System.Globalization.CultureInfo]::InvariantCulture) }
                    if ($v) { $kp += , @($k[0], $v) }
                }
            }
            foreach ($k in $kp) {
                $sp = New-Object System.Windows.Controls.StackPanel
                [void]$sp.Children.Add((& $newText $k[0] 11 '#5B6472'))
                [void]$sp.Children.Add((& $newText $k[1] 22 '#1B1F24' -Bold))
                [void]$ui.LatestKpis.Children.Add($sp)
            }
            foreach ($f in ($exports | Select-Object -First 5)) {
                $n = @(Get-ChildItem -Path (Join-Path $f.FullName 'rawDataJson') -Filter '*.json' -ErrorAction SilentlyContinue).Count
                [void]$ui.StartExports.Children.Add((& $newListRow $f.Name "$($f.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) · $n datasets" 'Open ↗' { param($s, $e) & $openPath "$($s.Tag)" } $f.FullName))
            }
        }
    }

    # ------------------------------------------------------------------
    # Collect data › Entra ID: sections grouped, searchable
    # ------------------------------------------------------------------
    $groupOf = @{
        UserInformation = 'Identity'; UserSignInActivity = 'Identity'; UserRegistrationDetails = 'Identity'
        EntraGroups = 'Identity'; EntraGroupsBasicInfo = 'Identity'; GroupMembers = 'Identity'; GroupWelcomeEmail = 'Identity'
        ConditionalAccess = 'Access'; RBAC = 'Access'; PasswordReset = 'Access'
        AppRegEnterpriseApps = 'Applications'; EnterpriseApps = 'Applications'
        TenantInformation = 'Tenant and summary'; TenantInformationDomain = 'Tenant and summary'; LicensesInformation = 'Tenant and summary'
        TenantPolicies = 'Tenant and summary'; Summary = 'Tenant and summary'
    }
    $groupOrder = @('Identity', 'Access', 'Applications', 'Tenant and summary', 'Other')
    $checks = [System.Collections.Generic.List[object]]::new()
    $groupCounters = @{}
    $colRows = @(0, 0)   # rows placed in each of the two columns; the next group goes to the shorter one
    foreach ($g in $groupOrder) {
        $defs = @($Registry | Where-Object { $(if ($groupOf.ContainsKey($_.Key)) { $groupOf[$_.Key] } else { 'Other' }) -eq $g } | Sort-Object Name)
        if (-not $defs.Count) { continue }
        $panel = New-Object System.Windows.Controls.StackPanel
        $panel.Margin = [System.Windows.Thickness]::new(0, 0, 26, 18)
        $head = New-Object System.Windows.Controls.DockPanel
        $cnt = & $newText '' 11 '#5B6472'
        [System.Windows.Controls.DockPanel]::SetDock($cnt, [System.Windows.Controls.Dock]::Right); [void]$head.Children.Add($cnt)
        $ht = & $newText $g.ToUpperInvariant() 11.5 '#0B2545' -Bold; [void]$head.Children.Add($ht)
        $hb = New-Object System.Windows.Controls.Border
        $hb.BorderBrush = & $brush '#E1E6EC'; $hb.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, 1)
        $hb.Padding = [System.Windows.Thickness]::new(0, 0, 0, 6); $hb.Margin = [System.Windows.Thickness]::new(0, 0, 0, 4); $hb.Child = $head
        [void]$panel.Children.Add($hb)
        $groupCounters[$g] = @{ Label = $cnt; Checks = [System.Collections.Generic.List[object]]::new(); Panel = $panel }
        foreach ($def in $defs) {
            $cb = New-Object System.Windows.Controls.CheckBox
            $cb.IsChecked = $true; $cb.Tag = $def.Key
            $cb.Margin = [System.Windows.Thickness]::new(0, 6, 0, 6)
            $stack = New-Object System.Windows.Controls.StackPanel
            $titleRow = New-Object System.Windows.Controls.StackPanel; $titleRow.Orientation = [System.Windows.Controls.Orientation]::Horizontal
            [void]$titleRow.Children.Add((& $newText $def.Name 13 '#1B1F24' -Bold))
            if ($def.Slow) { [void]$titleRow.Children.Add((& $newBadge 'Slow' '#FFF1DC' '#7A4A0E')) }
            if ("$($def.Description)" -match 'Entra ID P1') { [void]$titleRow.Children.Add((& $newBadge 'Entra ID P1' '#E5F0FB' '#0B3D6E')) }
            $desc = New-Object System.Windows.Controls.TextBlock
            $desc.Text = $def.Description; $desc.FontSize = 11.5; $desc.Foreground = & $brush '#5B6472'
            $desc.TextWrapping = [System.Windows.TextWrapping]::Wrap
            [void]$stack.Children.Add($titleRow); [void]$stack.Children.Add($desc)
            $cb.Content = $stack
            [void]$panel.Children.Add($cb)
            $checks.Add([pscustomobject]@{ Box = $cb; Def = $def; Group = $g; Text = "$($def.Name) $($def.Description)" })
            $groupCounters[$g].Checks.Add($cb)
        }
        $col = if ($colRows[1] -lt $colRows[0]) { 1 } else { 0 }
        [void]$ui.CollectorGroups.Children[$col].Children.Add($panel)
        $colRows[$col] += $defs.Count + 1
    }

    $updateSummary = {
        $sel = @($checks | Where-Object { $_.Box.IsChecked })
        $ui.SumSelected.Text = "$($sel.Count) of $($checks.Count)"
        $ui.SumSlow.Text = "$(@($sel | Where-Object { $_.Def.Slow }).Count)"
        $ui.SumP1.Text = "$(@($sel | Where-Object { "$($_.Def.Description)" -match 'Entra ID P1' }).Count)"
        foreach ($g in $groupCounters.Keys) {
            $c = $groupCounters[$g]
            $c.Label.Text = "$(@($c.Checks | Where-Object { $_.IsChecked }).Count) of $($c.Checks.Count)"
        }
        if ($state.Product -eq 'Entra' -and $state.Tab -eq 'Download') {
            $ui.StatusText.Text = "$($sel.Count) sections selected · a new export folder is created"
        }
    }
    foreach ($c in $checks) { $c.Box.Add_Checked({ & $updateSummary }); $c.Box.Add_Unchecked({ & $updateSummary }) }
    $ui.BtnAll.Add_Click({ foreach ($c in $checks) { $c.Box.IsChecked = $true } })
    $ui.BtnNone.Add_Click({ foreach ($c in $checks) { $c.Box.IsChecked = $false } })
    $ui.BtnQuick.Add_Click({ foreach ($c in $checks) { $c.Box.IsChecked = (-not $c.Def.Slow) } })
    $ui.SearchBox.Add_TextChanged({
        $q = "$($ui.SearchBox.Text)".Trim()
        $ui.SearchHint.Visibility = & $vis (-not $q)
        foreach ($c in $checks) { $c.Box.Visibility = & $vis ((-not $q) -or $c.Text -like "*$q*") }
        foreach ($g in $groupCounters.Keys) {
            $any = @($groupCounters[$g].Checks | Where-Object { $_.Visibility -eq [System.Windows.Visibility]::Visible }).Count
            $groupCounters[$g].Panel.Visibility = & $vis ($any -gt 0)
        }
    })

    # ------------------------------------------------------------------
    # Generate documents: Word language, logos, preview of the files
    # ------------------------------------------------------------------
    $wordLang = $ui.WordLanguage
    # the Word text is in Config\wordText.json, one entry per language (sv, en)
    $wordTextFile = Join-Path $entraRoot 'Config\wordText.json'
    foreach ($l in 'en', 'sv') { $null = $wordLang.Items.Add($l) }
    if ($wordLang.Items.Contains('en')) { $wordLang.SelectedItem = 'en' } elseif ($wordLang.Items.Count -gt 0) { $wordLang.SelectedIndex = 0 }

    $logoImgDir = Join-Path $entraRoot 'files\cache\logos'
    $pickLogo = {
        param($textbox, $baseName)
        $ofd = New-Object Microsoft.Win32.OpenFileDialog
        $ofd.Filter = 'Images (*.png;*.jpg;*.jpeg)|*.png;*.jpg;*.jpeg|All files (*.*)|*.*'
        if ($ofd.ShowDialog() -eq $true) {
            try {
                if (-not (Test-Path $logoImgDir)) { New-Item -Path $logoImgDir -ItemType Directory -Force | Out-Null }
                Get-ChildItem -Path $logoImgDir -Filter "$baseName.*" -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
                $dest = Join-Path $logoImgDir ($baseName + [System.IO.Path]::GetExtension($ofd.FileName))
                Copy-Item -LiteralPath $ofd.FileName -Destination $dest -Force
                $textbox.Text = $dest
            }
            catch { $textbox.Text = $ofd.FileName }
        }
    }
    $ui.BtnCompanyLogo.Add_Click({ & $pickLogo $ui.WordCompanyLogo 'companylogo' })
    $ui.BtnClientLogo.Add_Click({ & $pickLogo $ui.WordClientLogo 'clientlogo' })

    # On-premises: which areas the chosen export has data for (the others are turned off)
    $areaBoxes = @(@($ui.GenAreaAD, 'AD', @('ADForest', 'ADDomains')), @($ui.GenAreaServers, 'Servers', @('ServerInfo', 'DhcpServers', 'DnsServers', 'AdfsFarm', 'IisServers', 'WapServers')), @($ui.GenAreaSharePoint, 'SharePoint', @('SPFarm')))
    $updateAreas = {
        $src = & $chosenSource
        $missing = @()
        foreach ($ab in $areaBoxes) {
            $has = $false
            if ($src) { foreach ($n in $ab[2]) { if (Get-ChildItem -LiteralPath (Join-Path $src 'rawDataJson') -Filter "$n *.json" -ErrorAction SilentlyContinue | Select-Object -First 1) { $has = $true; break } } }
            $ab[0].IsEnabled = $has
            $ab[0].ToolTip = if ($has) { $null } else { 'No data for this area in the chosen export' }
            if (-not $has) { $missing += "$($ab[0].Content)" }
        }
        $ui.GenAreaHint.Text = if (-not $src) { 'No on-premises export yet - collect data under Collect data › On-premises first.' } elseif ($missing.Count) { "No data in this export for: $($missing -join ', ')." } else { 'Each area gets its own files.' }
    }
    $areasChosen = { @(foreach ($ab in $areaBoxes) { if ($ab[0].IsEnabled -and $ab[0].IsChecked) { $ab[1] } }) }
    $updateFiles = {
        $now = Get-Date
        $lines = @()
        $onPremSec = ($state.GenSection -eq 'OnPrem')
        if ($onPremSec) { & $updateAreas }
        $docLang = if ("$($wordLang.SelectedItem)" -eq 'en') { 'en' } else { 'sv' }
        $chosenAreas = if ($onPremSec) { @(& $areasChosen) } else { @() }
        if ($onPremSec) {
            foreach ($a in $chosenAreas) {
                if ($ui.DocExcel.IsChecked) { $lines += "excelkpi\$(Get-OnPremAreaName -Area $a) KPI $($now.ToString('yyyy-MM-dd_HH.mm.ss')).xlsx" }
                if ($ui.DocWord.IsChecked) { $lines += "word\$(if ($docLang -eq 'en') { 'System documentation' } else { 'Systemdokumentation' }) $(Get-OnPremAreaName -Area $a -Language $docLang) $($now.ToString('yyyy-MM-dd_HH.mm.ss')).docx + .pdf" }
            }
            if ($ui.DocSvg.IsChecked) { $lines += 'svg\  the maps of each area'; $lines += 'pdf\  a PDF copy of each map' }
            if ($ui.DocHtml.IsChecked) { $lines += 'html\  one report per area' }
            if (-not $chosenAreas.Count) { $lines = @() }
        }
        else {
            if ($ui.DocExcel.IsChecked) { $lines += "excelkpi\KPI $($now.ToString('yyyy-MM-dd_HH.mm.ss')).xlsx" }
            if ($ui.DocSvg.IsChecked) { $lines += 'svg\  one file per map'; $lines += 'pdf\  a PDF copy of each map' }
            if ($ui.DocHtml.IsChecked) { $lines += 'html\  one report with every map' }
            if ($ui.DocWord.IsChecked) { $lines += 'word\  system documentation (.docx)'; $lines += 'pdf\   the system documentation as PDF' }
        }
        $ui.FilesPreview.Text = if ($lines) { "In <export>\Report:`n" + ($lines -join "`n") } else { 'Nothing selected.' }
        if ($state.Product -eq 'Generate') {
            $n = @($ui.DocExcel, $ui.DocSvg, $ui.DocHtml, $ui.DocWord | Where-Object { $_.IsChecked }).Count
            $src = & $chosenSource
            $ui.StatusText.Text = "$n of 4 outputs selected · $(if ($state.GenSection -eq 'OnPrem') { "on-premises · $(@(& $areasChosen).Count) area(s)" } else { 'Entra ID' }) · source: $(if ($src) { Split-Path $src -Leaf } else { 'none' })"
        }
    }
    foreach ($d in @($ui.DocExcel, $ui.DocSvg, $ui.DocHtml, $ui.DocWord)) { $d.Add_Checked({ & $updateFiles }); $d.Add_Unchecked({ & $updateFiles }) }
    $wordLang.Add_SelectionChanged({ & $updateFiles })
    $sourceList.Add_SelectionChanged({ & $updateFiles })
    foreach ($ab in $areaBoxes) { $ab[0].Add_Checked({ & $updateFiles }); $ab[0].Add_Unchecked({ & $updateFiles }) }

    # Generate documents: section Entra ID and Microsoft 365, or On-premises
    $primaryStyle = $window.FindResource('PrimaryButton'); $secondaryStyle = $window.FindResource('SecondaryButton')
    $setSection = {
        param([string]$Section, [switch]$SelectNewest)
        $state.GenSection = $Section
        $on = ($Section -eq 'OnPrem')
        $ui.GenSecOnPrem.Style = if ($on) { $primaryStyle } else { $secondaryStyle }
        $ui.GenSecEntra.Style = if ($on) { $secondaryStyle } else { $primaryStyle }
        $ui.GenAreaCard.Visibility = & $vis $on
        $ui.TileExcelHint.Text = if ($on) { 'Excel · one workbook per area' } else { 'Excel · dashboard and sheets 01-10' }
        $ui.TileSvgHint.Text = if ($on) { 'The maps of each area with PDF copies' } else { '17 maps with PDF copies' }
        $ui.TileHtmlHint.Text = if ($on) { 'One file per area with its maps and tables' } else { 'One file with every map' }
        $ui.TileWordHint.Text = if ($on) { 'One document per area, with a PDF copy' } else { 'Cover, summary and chapters, with a PDF copy' }
        & $populateSource -SelectNewest:$SelectNewest
        & $updateFiles
    }
    $ui.GenSecEntra.Add_Click({ if (-not $state.Running) { & $setSection 'Entra' -SelectNewest } })
    $ui.GenSecOnPrem.Add_Click({ if (-not $state.Running) { & $setSection 'OnPrem' -SelectNewest } })

    # ------------------------------------------------------------------
    # Tools: PowerShell 7 (version here, install or update with winget)
    # ------------------------------------------------------------------
    $fillPs = {
        param([switch]$Online)
        $old = $window.Cursor; $window.Cursor = [System.Windows.Input.Cursors]::Wait
        try { $i = Get-AutodocPowerShellInfo -Online:$Online } finally { $window.Cursor = $old }
        $state.PsInfo = $i
        $ui.PsSession.Text = "PowerShell $($i.SessionVersion) · $(if ($i.SessionEdition -eq 'Desktop') { 'Windows PowerShell' } else { 'PowerShell 7' })"
        $ui.PsInstalled.Text = if ($i.PwshVersion) { "$($i.PwshVersion)" } else { 'Not installed' }
        $ui.PsInstalled.ToolTip = $i.PwshPath
        $ui.PsLatest.Text = if ($i.Latest) { "$($i.Latest)" } elseif ($Online) { 'Could not be read (no internet?)' } else { 'Not checked - Check for updates' }
        $ui.PsWinget.Text = if ($i.Winget) { 'Available' } else { 'Not available - install App Installer from the Microsoft Store' }
        $upToDate = $i.PwshVersion -and $i.Latest -and $i.PwshVersion -ge $i.Latest
        $ui.BtnPsUpdate.Content = if (-not $i.PwshVersion) { 'Install PowerShell 7' } elseif ($i.Latest -and -not $upToDate) { "Update to $($i.Latest)" } elseif ($upToDate) { 'PowerShell 7 is up to date' } else { 'Update PowerShell 7' }
        $ui.BtnPsUpdate.IsEnabled = [bool]$i.Winget -and -not $upToDate
        $ui.PsHint.Text = if ($i.SessionEdition -eq 'Desktop') {
            'This Autodoc session runs in Windows PowerShell 5.1, where Microsoft Graph only works in version 2.33.0. Install PowerShell 7 and run Autodoc there - in VS Code: PowerShell: Show Session Menu > PowerShell 7.'
        } else { 'Autodoc runs in PowerShell 7. Updating installs the new version for the next start.' }
    }
    $ui.BtnPsCheck.Add_Click({ & $fillPs -Online })
    $ui.BtnPsUpdate.Add_Click({
        if ($state.Running) { return }
        & $runRequest ([pscustomobject]@{ Action = 'UpdatePowerShell' }) 'PowerShell 7 · install or update'
        & $fillPs -Online
    })

    # ------------------------------------------------------------------
    # Tools and Settings: the PowerShell modules Autodoc uses
    # ------------------------------------------------------------------
    # one module row: name and what it is used for on the left, a status or the source on the right
    $newModRow = {
        param($m, [string]$right, [string]$rightColor = '#5B6472')
        $line = New-Object System.Windows.Controls.Border
        $line.BorderBrush = & $brush '#F0F2F5'; $line.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, 1)
        $line.Padding = [System.Windows.Thickness]::new(0, 6, 0, 6)
        $g = New-Object System.Windows.Controls.Grid
        foreach ($w in @(260, 0, 260)) { $c = New-Object System.Windows.Controls.ColumnDefinition; $c.Width = if ($w) { [System.Windows.GridLength]::new($w) } else { [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star) }; [void]$g.ColumnDefinitions.Add($c) }
        $n = & $newText "$($m.Name)" 13 '#1B1F24' -Bold
        $u = & $newText "$($m.UsedFor)" 12 '#5B6472'; $u.TextWrapping = [System.Windows.TextWrapping]::Wrap; $u.Margin = [System.Windows.Thickness]::new(0, 0, 12, 0)
        $r = & $newText $right 12 $rightColor; $r.TextWrapping = [System.Windows.TextWrapping]::Wrap; $r.TextAlignment = [System.Windows.TextAlignment]::Right
        [System.Windows.Controls.Grid]::SetColumn($u, 1); [System.Windows.Controls.Grid]::SetColumn($r, 2)
        foreach ($e in @($n, $u, $r)) { [void]$g.Children.Add($e) }
        $line.Child = $g
        $line
    }
    $fillModules = {
        $ui.ToolModules.Children.Clear(); $ui.SetModules.Children.Clear()
        $mods = @()
        try { $mods = @(Get-AutodocModuleStatus -Settings $settingsData) }
        catch { $ui.ModSummary.Text = "The modules could not be read: $(Get-AutodocErrorDetail $_)"; return }
        $local = @($mods | Where-Object { $_.Install -ne 'Role' })
        $missing = @($local | Where-Object { -not $_.Installed })
        foreach ($m in $mods) {
            $status = if ($m.Install -eq 'Role') { if ($m.Installed) { "On the server · here $($m.Installed)" } else { "On the server ($($m.Source))" } } elseif ($m.Installed) { "Installed $($m.Installed)" } else { 'Not installed' }
            $col = if ($m.Install -ne 'Role' -and -not $m.Installed) { '#9A5A12' } elseif ($m.Installed) { '#1E7F4F' } else { '#5B6472' }
            [void]$ui.ToolModules.Children.Add((& $newModRow $m $status $col))
            [void]$ui.SetModules.Children.Add((& $newModRow $m "$($m.Source) · $($m.Location)"))
        }
        $ui.ModSummary.Text = "$($local.Count - $missing.Count) of $($local.Count) modules for this computer are installed$(if ($missing.Count) { " · missing: $(($missing | ForEach-Object { $_.Name }) -join ', ')" })."
        $ui.BtnModInstall.Content = if ($missing.Count) { "Install missing modules ($($missing.Count))" } else { 'All modules are installed' }
        $ui.BtnModInstall.IsEnabled = [bool]$missing.Count
        $state.ModulesRead = $true
    }
    $ui.BtnModCheck.Add_Click({ & $fillModules })
    $ui.BtnModInstall.Add_Click({
        if ($state.Running) { return }
        & $runRequest ([pscustomobject]@{ Action = 'InstallModules' }) 'PowerShell modules · install'
        & $fillModules
    })

    # ------------------------------------------------------------------
    # History and Settings
    # ------------------------------------------------------------------
    $refreshHistory = {
        $ui.HistoryExports.Children.Clear(); $ui.HistoryLogs.Children.Clear()
        foreach ($f in (& $getExports)) {
            $n = @(Get-ChildItem -Path (Join-Path $f.FullName 'rawDataJson') -Filter '*.json' -ErrorAction SilentlyContinue).Count
            $rep = if (Test-Path (Join-Path $f.FullName 'Report')) { ' · has reports' } else { '' }
            [void]$ui.HistoryExports.Children.Add((& $newListRow $f.Name "$($f.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) · $n datasets$rep" 'Open ↗' { param($s, $e) & $openPath "$($s.Tag)" } $f.FullName))
        }
        if (-not $ui.HistoryExports.Children.Count) { [void]$ui.HistoryExports.Children.Add((& $newText 'No exports yet.' 12 '#5B6472')) }
        $logs = @(Get-ChildItem -Path $logsDir -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 40)
        foreach ($l in $logs) {
            [void]$ui.HistoryLogs.Children.Add((& $newListRow $l.BaseName "$($l.LastWriteTime.ToString('yyyy-MM-dd HH:mm')) · $([math]::Max(1, [math]::Round($l.Length / 1KB))) KB" 'Open ↗' { param($s, $e) & $openPath "$($s.Tag)" } $l.FullName))
        }
        if (-not $logs.Count) { [void]$ui.HistoryLogs.Children.Add((& $newText 'No runs logged yet.' 12 '#5B6472')) }
    }
    $ui.BtnShowHistory.Add_Click({ & $selectPage 'History' })
    $ui.BtnOpenLogs.Add_Click({ & $openPath $logsDir })

    $ui.SetExports.Text = "$ExportsRoot"; $ui.SetConfig.Text = (Join-Path $entraRoot 'Config'); $ui.SetTemplates.Text = $wordTextFile
    $ui.BtnOpenExports.Add_Click({ & $openPath $ExportsRoot })
    $ui.BtnOpenConfig.Add_Click({ & $openPath (Join-Path $entraRoot 'Config') })
    $ui.BtnOpenTemplates.Add_Click({ & $openPath (Join-Path $entraRoot 'Config') })
    if ($settingsData -and $settingsData.Scopes) {
        foreach ($s in @($settingsData.Scopes | Sort-Object)) { $b = & $newBadge $s '#E5F0FB' '#0B3D6E'; $b.Margin = [System.Windows.Thickness]::new(0, 0, 6, 6); [void]$ui.SetScopes.Children.Add($b) }
    }
    $ver = '1.0'
    try { $vj = Get-Content -LiteralPath (Join-Path $projectRoot 'Config\Version.json') -Raw -Encoding UTF8 | ConvertFrom-Json; if ($vj.version) { $ver = "$($vj.version)" } } catch { }
    $ui.SetAbout.Text = "Autodoc $ver · PowerShell $($PSVersionTable.PSVersion) ($($PSVersionTable.PSEdition))"
    $window.Title = "Autodoc $ver"

    # ------------------------------------------------------------------
    # navigation
    # ------------------------------------------------------------------
    $navItems = @($ui.NavStart, $ui.NavEntra, $ui.NavOnPrem, $ui.NavGenerate, $ui.NavTools, $ui.NavHistory, $ui.NavSettings)
    $titles = @{ Start = 'Start'; Entra = 'Entra ID'; OnPrem = 'On-premises'; Generate = 'Generate documents'; Tools = 'Tools'; History = 'History'; Settings = 'Settings' }

    # On-premises page: how many parts are chosen and where the latest on-premises export is
    $updateOnPrem = {
        $n = @($ui.OnPremAD, $ui.OnPremServer, $ui.OnPremDhcp, $ui.OnPremDns, $ui.OnPremAdfs, $ui.OnPremIis, $ui.OnPremWap, $ui.OnPremSharePoint | Where-Object { $_.IsChecked }).Count
        $last = @(& $getOnPremExports) | Select-Object -First 1
        $ui.OnPremResult.Text = "The data is saved in OnPrem\files\exports. Build the documents under Generate documents › On-premises: KPI workbook, maps, HTML and Word for Active Directory, Servers and SharePoint Server." +
            $(if ($last) { " Latest on-premises export: $($last.Name)." } else { '' })
        if ($state.Product -eq 'OnPrem') { $ui.StatusText.Text = "$n of 8 parts selected" }
    }
    foreach ($c in @($ui.OnPremAD, $ui.OnPremServer, $ui.OnPremDhcp, $ui.OnPremDns, $ui.OnPremAdfs, $ui.OnPremIis, $ui.OnPremWap, $ui.OnPremSharePoint)) { $c.Add_Checked({ & $updateOnPrem }); $c.Add_Unchecked({ & $updateOnPrem }) }

    # Collect data › Entra ID only collects; Generate documents builds every document from an export
    $updateLayout = {
        $p = $state.Product
        $state.Tab = if ($p -eq 'Generate') { 'Generate' } else { 'Download' }
        $isGen = ($p -eq 'Generate')
        $ui.PageTabs.Visibility = & $vis $false; $ui.PageTabsLine.Visibility = & $vis $false
        $ui.PageTitle.Text = $titles[$p]
        $ui.Crumb.Text = if ($p -in 'Entra', 'OnPrem') { "Collect data  ›  $($titles[$p])" } else { 'Autodoc' }

        $ui.PageStart.Visibility         = & $vis ($p -eq 'Start')
        $ui.PageEntraDownload.Visibility = & $vis ($p -eq 'Entra')
        $ui.PageEntraGenerate.Visibility = & $vis $isGen
        $ui.PageOnPrem.Visibility        = & $vis ($p -eq 'OnPrem')
        $ui.PageTools.Visibility         = & $vis ($p -eq 'Tools')
        $ui.PageHistory.Visibility       = & $vis ($p -eq 'History')
        $ui.PageSettings.Visibility      = & $vis ($p -eq 'Settings')
        $ui.PageRunning.Visibility       = & $vis $false

        $side = ($p -eq 'Entra' -or $isGen)
        $ui.SidePanel.Visibility = & $vis $side
        $ui.SideColumn.Width = if ($side) { [System.Windows.GridLength]::new(320) } else { [System.Windows.GridLength]::new(0) }
        $ui.SideSummary.Visibility   = & $vis ($p -eq 'Entra')
        $ui.SideFormats.Visibility   = & $vis ($p -eq 'Entra')
        $ui.SideSource.Visibility    = & $vis $isGen
        $ui.SideFiles.Visibility     = & $vis $isGen
        $ui.SourceLabel.Text = 'Source'
        $ui.SourceHint.Text = 'The documents are built from this export.'

        $ui.BtnRun.Visibility = & $vis ($p -notin 'History', 'Settings', 'Tools')
        $ui.BtnRun.Content = if ($isGen) { 'Generate documents' } else { 'Download data' }
        $ui.BtnCancel.Content = 'Close'
        switch ($p) {
            'Start' { $ui.StatusText.Text = 'Ready' }
            'History' { $ui.StatusText.Text = 'Earlier exports and run logs' }
            'Settings' { $ui.StatusText.Text = 'Folders, permissions and version' }
            'Tools' { $ui.StatusText.Text = 'PowerShell 7: version, check for updates, install or update' }
            'Generate' { & $updateFiles }
            'OnPrem' { & $updateOnPrem }
            default { & $updateSummary }
        }
        # the action button changes its job on the same spot: the second click of a double click must not start it
        $state.RunGuardUntil = (Get-Date).AddMilliseconds(500)
    }

    $selectPage = {
        param([string]$product)
        if ($state.Running) { return }
        # leaving the result page through the menu or a step card: the action button is no longer 'Back'
        $state.ShowingResult = $false
        $state.Product = $product
        foreach ($n in $navItems) {
            $on = ("$($n.Tag)" -eq $product)
            $n.Background = if ($on) { & $brush '#163B66' } else { [System.Windows.Media.Brushes]::Transparent }
            $n.BorderThickness = if ($on) { [System.Windows.Thickness]::new(3, 0, 0, 0) } else { [System.Windows.Thickness]::new(0) }
            $n.Padding = if ($on) { [System.Windows.Thickness]::new(13, 8, 16, 8) } else { [System.Windows.Thickness]::new(16, 8, 16, 8) }
            $label = $n.Child.Children[1]; $icon = $n.Child.Children[0]
            $label.Foreground = if ($on) { [System.Windows.Media.Brushes]::White } else { & $brush '#A9C4E6' }
            $label.FontWeight = if ($on) { [System.Windows.FontWeights]::SemiBold } else { [System.Windows.FontWeights]::Normal }
            $icon.Stroke = if ($on) { [System.Windows.Media.Brushes]::White } else { & $brush '#A9C4E6' }
        }
        if ($product -eq 'Start') { & $refreshStart }
        if ($product -eq 'History') { & $refreshHistory }
        if ($product -eq 'Tools' -and -not $state.PsInfo) { & $fillPs }
        if ($product -in 'Tools', 'Settings' -and -not $state.ModulesRead) { & $fillModules }
        & $updateLayout
    }
    # a menu item or a step card acts only when the mouse button went down AND up on it: a release that
    # started somewhere else (a double click, a click in a sign-in window above this one) changes nothing
    $window.Add_PreviewMouseLeftButtonDown({ $state.Pressed = $null })
    $pressStart = { param($ctl, $e) $state.Pressed = $ctl }
    $pressEnd = { param($ctl) $ok = [object]::ReferenceEquals($state.Pressed, $ctl); $state.Pressed = $null; $ok }
    foreach ($n in $navItems) {
        $n.Add_MouseLeftButtonDown($pressStart)
        $n.Add_MouseLeftButtonUp({ param($ctl, $e) if (& $pressEnd $ctl) { & $selectPage "$($ctl.Tag)" } })
        $n.Add_MouseEnter({ param($ctl, $e) if ("$($ctl.Tag)" -ne $state.Product) { $ctl.Background = & $brush '#12304F' } })
        $n.Add_MouseLeave({ param($ctl, $e) if ("$($ctl.Tag)" -ne $state.Product) { $ctl.Background = [System.Windows.Media.Brushes]::Transparent } })
    }
    foreach ($c in @($ui.StepDownload, $ui.StepGenerate)) { $c.Add_MouseLeftButtonDown($pressStart) }
    $ui.StepDownload.Add_MouseLeftButtonUp({ param($ctl, $e) if (& $pressEnd $ctl) { & $selectPage 'Entra' } })
    $ui.StepGenerate.Add_MouseLeftButtonUp({ param($ctl, $e) if (& $pressEnd $ctl) { & $selectPage 'Generate' } })

    # ------------------------------------------------------------------
    # running a request: Running page, steps, log, progress
    # ------------------------------------------------------------------
    # an error in a button or other event handler is written to the log and the window stays open:
    # unhandled, it ends ShowDialog in Windows PowerShell and can end the whole process in PowerShell 7
    $showError = {
        param($err)
        $detail = Get-AutodocErrorDetail $err
        $where = if ($err -is [System.Management.Automation.ErrorRecord]) { "$($err.InvocationInfo.ScriptName):$($err.InvocationInfo.ScriptLineNumber)" }
                 elseif ($err -is [System.Management.Automation.IContainsErrorRecord]) { "$($err.ErrorRecord.InvocationInfo.ScriptName):$($err.ErrorRecord.InvocationInfo.ScriptLineNumber)" }
                 else { '' }
        $text = "WINDOW ERROR: $detail$(if ($where -and $where -ne ':0') { "  ($where)" })"
        try { $ui.RunLog.AppendText("$(Get-Date -Format 'HH:mm:ss')  $text`r`n"); $ui.RunLog.ScrollToEnd(); $ui.StatusText.Text = $(if ($state.Running) { 'Running · an error was caught - see the log' } else { 'An error was caught - see the log. The window stays open.' }) } catch { }
        Write-Host $text -ForegroundColor Red
    }
    $window.Dispatcher.Add_UnhandledException({
        param($sender, $e)
        $e.Handled = $true
        & $showError $e.Exception
    })

    # ------------------------------------------------------------------
    # time per step: how long each step took last time on this computer
    # (files\cache\StepTimes.json), the countdown and the clock time it is ready
    # ------------------------------------------------------------------
    $stepTimesFile = Join-Path (Join-Path (Join-Path $entraRoot 'files') 'cache') 'StepTimes.json'
    $readStepTimes = {
        $h = @{}
        try {
            if (Test-Path $stepTimesFile) {
                $j = Get-Content -Path $stepTimesFile -Raw -Encoding UTF8 | ConvertFrom-Json
                foreach ($p in $j.PSObject.Properties) { $h[$p.Name] = [double]$p.Value }
            }
        } catch { }
        $h
    }
    $saveStepTimes = {
        param($rows)
        try {
            $h = & $readStepTimes
            $n = 0
            foreach ($r in $rows) { if ($r.State -eq 'done' -and -not $r.Forced -and $null -ne $r.Seconds) { $h[$r.Key] = [math]::Round($r.Seconds, 1); $n++ } }
            if (-not $n) { return }
            $o = [ordered]@{}; foreach ($k in @($h.Keys | Sort-Object)) { $o[$k] = $h[$k] }
            $dir = Split-Path $stepTimesFile
            if (-not (Test-Path $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
            Set-Content -Path $stepTimesFile -Value ([pscustomobject]$o | ConvertTo-Json) -Encoding UTF8
        } catch { }
    }
    $fmtSpan = {
        param([double]$sec)
        $sec = [math]::Max(0, [math]::Round($sec))
        if ($sec -lt 60) { return "$([int]$sec) s" }
        $m = [int][math]::Floor($sec / 60)
        if ($m -lt 10) { return "$m min $([int]($sec % 60)) s" }
        if ($m -lt 60) { return "$m min" }
        "$([int][math]::Floor($m / 60)) h $($m % 60) min"
    }
    # fills the time column of the running and waiting steps; returns the text next to the title
    $updateTimes = {
        param($rows, [datetime]$now, [double]$elapsed)
        $at = $now; $left = 0.0; $unknown = 0
        foreach ($r in $rows) {
            if ($r.State -eq 'run') {
                $in = ($now - $r.Started).TotalSeconds
                $rem = $null
                $n = $r.Count - $r.CountBase
                if ($r.Total -gt 0 -and $n -ge 20 -and $r.Count -lt $r.Total) { $rem = ($now - $r.ItemsStarted).TotalSeconds / $n * ($r.Total - $r.Count) }
                elseif ($r.Est -and $r.Est - $in -ge 5) { $rem = $r.Est - $in }
                if ($null -ne $rem) { $at = $at.AddSeconds($rem); $left += $rem; $r.Time.Text = "$(& $fmtSpan $rem) left · $($at.ToString('HH:mm'))" }
                else { $unknown++; $r.Time.Text = & $fmtSpan $in }
            }
            elseif ($r.State -eq 'wait') {
                if ($r.Est) { $at = $at.AddSeconds($r.Est); $left += $r.Est; $r.Time.Text = "≈ $(& $fmtSpan $r.Est) · $($at.ToString('HH:mm'))" }
                else { $unknown++; $r.Time.Text = '' }
            }
        }
        $text = "Elapsed $(& $fmtSpan $elapsed)"
        if ($left -ge 1) {
            $text += " · ≈ $(& $fmtSpan $left) left · ready ≈ $($at.ToString('HH:mm'))"
            if ($unknown) { $text += ' (more for steps not timed before)' }
        }
        $text
    }

    $doEvents = {
        $frame = New-Object System.Windows.Threading.DispatcherFrame
        $cb = [System.Windows.Threading.DispatcherOperationCallback] { param($f) $f.Continue = $false; return $null }
        [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, $cb, $frame)
        [System.Windows.Threading.Dispatcher]::PushFrame($frame)
    }

    # the steps of a request, matched against the section lines the run writes
    $stepsFor = {
        param($request)
        $steps = @()
        switch ($request.Action) {
            'Collect' {
                $seen = @{}
                foreach ($def in $Registry) {
                    if (@($request.Collectors) -notcontains $def.Key) { continue }
                    $owner = if ($def.Owner) { $def.Owner } else { $def.Key }
                    if ($seen.ContainsKey($owner)) { continue }
                    $seen[$owner] = $true
                    $steps += @{ Name = $def.Name; Match = "^=+ $([regex]::Escape($def.Name)) =+" }
                }
            }
            'ReportDocs' {
                $names = @{ Excel = 'KPI workbook'; Svg = 'SVG maps'; Html = 'HTML report'; Word = 'Word system documentation' }
                foreach ($f in @($request.Formats)) { $steps += @{ Name = $(if ($names[$f]) { $names[$f] } else { $f }); Match = "^Report run: $([regex]::Escape($f))\b" } }
            }
            'UpdatePowerShell' { $steps += @{ Name = 'PowerShell 7'; Match = '.' } }
            'InstallModules' { $steps += @{ Name = 'PowerShell modules'; Match = '.' } }
            'CollectOnPrem' {
                $names = [ordered]@{ AD = 'Active Directory'; Server = 'Windows servers'; Dhcp = 'DHCP'; Dns = 'DNS'; Adfs = 'AD FS'; Iis = 'IIS'; Wap = 'Web Application Proxy'; SharePoint = 'SharePoint Server' }
                foreach ($k in $names.Keys) { if (@($request.Parts) -contains $k) { $steps += @{ Name = $names[$k]; Match = "^=+ $([regex]::Escape($names[$k])) =+" } } }
            }
            'Connect' {
                $steps += @{ Name = 'Microsoft Graph modules'; Match = '^-> Checking required modules' }
                $steps += @{ Name = 'Sign-in and check'; Match = '^(Connecting to|Checking the) Microsoft Graph' }
            }
        }
        $steps
    }

    $runRequest = {
        param($request, [string]$label)
        $steps = @(& $stepsFor $request)
        $stepTimes = & $readStepTimes
        $rows = @()
        $ui.RunSteps.Children.Clear()
        foreach ($s in $steps) {
            $g = New-Object System.Windows.Controls.Grid
            $g.Margin = [System.Windows.Thickness]::new(0, 7, 0, 7)
            $g.Margin = [System.Windows.Thickness]::new(0, 7, 6, 7)
            foreach ($w in @(30, 250, 0, 175)) {
                $cd = New-Object System.Windows.Controls.ColumnDefinition
                $cd.Width = if ($w) { [System.Windows.GridLength]::new($w) } else { [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star) }
                $g.ColumnDefinitions.Add($cd)
            }
            $icon = & $newText '○' 15 '#9AA5B1' -Bold
            $name = & $newText $s.Name 13 '#9AA5B1' -Bold; [System.Windows.Controls.Grid]::SetColumn($name, 1)
            $detail = & $newText '' 12 '#5B6472'; [System.Windows.Controls.Grid]::SetColumn($detail, 2); $detail.Margin = [System.Windows.Thickness]::new(0, 0, 10, 0)
            $time = & $newText '' 12 '#5B6472'; $time.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Right; [System.Windows.Controls.Grid]::SetColumn($time, 3)
            foreach ($el in @($icon, $name, $detail, $time)) { [void]$g.Children.Add($el) }
            [void]$ui.RunSteps.Children.Add($g)
            $key = "$($request.Action)|$($s.Name)"
            $rows += @{ Step = $s; Key = $key; Est = $(if ($stepTimes.ContainsKey($key)) { [double]$stepTimes[$key] } else { $null }); Icon = $icon; Name = $name; Detail = $detail; Time = $time
                State = 'wait'; Started = $null; Warn = $false; Seconds = $null; Forced = $false; Total = 0; Count = 0; CountBase = 0; ProgLabel = $null; ItemsStarted = $null }
        }
        $setRow = {
            param($r, $st)
            $r.State = $st
            switch ($st) {
                'run' { $r.Icon.Text = '●'; $r.Icon.Foreground = & $brush '#0F6CBD'; $r.Name.Foreground = & $brush '#1B1F24'; $r.Started = Get-Date }
                'done' {
                    if ($r.Warn) { $r.Icon.Text = '!'; $r.Icon.Foreground = & $brush '#D9822B' } else { $r.Icon.Text = '✓'; $r.Icon.Foreground = & $brush '#1E7F4F' }
                    $r.Name.Foreground = & $brush '#1B1F24'
                    if ($r.Started) { $d = (Get-Date) - $r.Started; $r.Seconds = $d.TotalSeconds; $r.Time.Text = & $fmtSpan $d.TotalSeconds }
                }
            }
        }

        $state.Running = $true; $state.Cancel = $false; $state.OutputFolder = $null
        $state.LastPage = $state.Product
        foreach ($el in @($ui.PageStart, $ui.PageEntraDownload, $ui.PageEntraGenerate, $ui.PageOnPrem, $ui.PageTools, $ui.PageHistory, $ui.PageSettings)) { $el.Visibility = & $vis $false }
        $ui.PageRunning.Visibility = & $vis $true
        $ui.SidePanel.Visibility = & $vis $false; $ui.SideColumn.Width = [System.Windows.GridLength]::new(0)
        $ui.PageTabs.Visibility = & $vis $false; $ui.PageTabsLine.Visibility = & $vis $false
        $ui.PageTitle.Text = $label; $ui.Crumb.Text = "$($ui.Crumb.Text)  ›  Running"
        $ui.RunTitle.Text = "$label · 0 of $($steps.Count) done"
        $ui.RunProgress.Value = 0; $ui.RunLog.Clear(); $ui.RunElapsed.Text = ''
        $ui.BtnRun.Visibility = & $vis $false
        $ui.BtnCancel.Content = 'Cancel run'
        # the running text: sign-in hint only for runs that sign in; after the sign-in it names tenant and account
        $runStatus = if ($request.Action -in 'ReportDocs', 'UpdatePowerShell', 'InstallModules', 'CollectOnPrem') { 'Running' }
                     else { 'Running · if a question or a sign-in window appears, answer it (it may be behind this window)' }
        $ui.StatusText.Text = $runStatus
        & $doEvents

        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        $lastPump = 0; $pending = ''; $current = -1; $errors = 0; $outcome = 'done'
        $waitStatus = $false   # the status line shows a wait (question, sign-in) that the next output line ends
        # every line is also written to the terminal (PowerShell window, Windows Terminal, the VS Code terminal);
        # straight to the console: Write-Host would put every line in the transcript a second time.
        # Only the ISE has no console - there the log in the window shows it.
        $echoOn = $Host.Name -ne 'Windows PowerShell ISE Host'
        $echo = {
            param([string]$t, $c, [bool]$nn)
            if (-not $echoOn) { return }
            try {
                $old = [Console]::ForegroundColor
                try { if ($null -ne $c) { [Console]::ForegroundColor = $c }; if ($nn) { [Console]::Write($t) } else { [Console]::WriteLine($t) } }
                finally { [Console]::ForegroundColor = $old }
            } catch { }
        }
        # dot-sourced below, so it updates $pending, $current, $errors and $lastPump of this run
        $onItem = {
            param($item)
            if ($state.Cancel) { throw [System.OperationCanceledException]::new('Cancelled by user') }
            $text = $null; $color = $null; $noNewLine = $false
            if ($item -is [System.Management.Automation.InformationRecord]) {
                $md = $item.MessageData
                if ($md -is [System.Management.Automation.HostInformationMessage]) { $text = "$($md.Message)"; $color = $md.ForegroundColor; $noNewLine = [bool]$md.NoNewLine }
                else { $text = "$md" }
                & $echo $text $color $noNewLine
            }
            elseif ($item -is [System.Management.Automation.ErrorRecord]) { $text = "ERROR: $(Get-AutodocErrorDetail $item)"; $color = [ConsoleColor]::Red; & $echo $text $color $false }
            # warnings and ordinary output are not written to the transcript when they are captured here:
            # Out-Host shows them in the terminal and writes them to the transcript, as a run without the window does
            elseif ($item -is [System.Management.Automation.WarningRecord]) { $text = "WARNING: $($item.Message)"; $color = [ConsoleColor]::Yellow; $text | Out-Host }
            elseif ($item -is [System.Management.Automation.VerboseRecord] -or $item -is [System.Management.Automation.DebugRecord]) { return }
            elseif ($null -eq $item) { return }
            elseif ($item -is [string]) { $text = $item; $text | Out-Host }
            else { $text = ("$($item | Out-String -Width 200)").Trim("`r", "`n"); if (-not $text.Trim()) { return }; $text | Out-Host }

            if ($noNewLine) { $pending += $text; return }
            $line = $pending + $text; $pending = ''
            $ui.RunLog.AppendText("$(Get-Date -Format 'HH:mm:ss')  $line`r`n")
            if ($ui.RunLog.LineCount -gt 4000) { $ui.RunLog.Text = ($ui.RunLog.Text -split "`r`n" | Select-Object -Last 3000) -join "`r`n" }
            $ui.RunLog.ScrollToEnd()

            # step changes on the section lines
            $trim = $line.Trim()
            for ($i = [math]::Max(0, $current + 1); $i -lt $rows.Count; $i++) {
                if ($trim -match $rows[$i].Step.Match) {
                    if ($current -ge 0 -and $rows[$current].State -eq 'run') { & $setRow $rows[$current] 'done' }
                    $current = $i; & $setRow $rows[$i] 'run'
                    break
                }
            }
            if ($current -ge 0) {
                if ($trim -and $trim -notmatch '^=+') { $rows[$current].Detail.Text = $trim; $rows[$current].Detail.ToolTip = $trim }
                # "Read 2500 users in total." then one "Process user: ..." line per item: the countdown follows the pace
                if ($trim -match '^Read (\d+) \S+ in total') { $rows[$current].Total = [int]$Matches[1] }
                elseif ($trim -match '^Process [^:]+: ') { if (-not $rows[$current].ItemsStarted) { $rows[$current].ItemsStarted = Get-Date }; $rows[$current].Count++ }
                # "Progress: <what> 400 of 18000 users": the pace is measured from the first line of each <what>
                elseif ($trim -match '^Progress: (.+?) (\d+) of (\d+)\b') {
                    $pr = $rows[$current]
                    if ($pr.ProgLabel -ne $Matches[1]) { $pr.ProgLabel = $Matches[1]; $pr.ItemsStarted = Get-Date; $pr.CountBase = [int]$Matches[2] }
                    $pr.Count = [int]$Matches[2]; $pr.Total = [int]$Matches[3]
                }
                if ($color -eq [ConsoleColor]::Red) { $rows[$current].Warn = $true; $errors++ }
            }
            elseif ($color -eq [ConsoleColor]::Red) { $errors++ }
            # a question or the sign-in blocks the run: show it now; the next output line means it is
            # answered or signed in, and the status line goes back to the running text
            if ($trim -match '^QUESTION:') {
                $ui.StatusText.Text = 'A question waits in the PowerShell window - answer it there to continue'
                $waitStatus = $true; $lastPump = -100000
            }
            elseif ($trim -match '^Connected to Microsoft Graph\. Tenant: (.+), account: (.*)$') {
                $runStatus = "Running · signed in to $($Matches[1])$(if ($Matches[2].Trim()) { " as $($Matches[2].Trim())" })"
                $waitStatus = $false
                if (-not $state.Cancel) { $ui.StatusText.Text = $runStatus }
            }
            elseif ($trim -match '^Collection stopped') {
                $runStatus = 'Running · not signed in - see the log'
                $waitStatus = $false
                if (-not $state.Cancel) { $ui.StatusText.Text = $runStatus }
            }
            elseif ($trim -match '^Connecting to Microsoft Graph') {
                $ui.StatusText.Text = 'Waiting for the sign-in to Microsoft Graph - the sign-in window may be behind this window'
                $waitStatus = $true; $lastPump = -100000
            }
            elseif ($waitStatus) {
                $waitStatus = $false
                if (-not $state.Cancel) { $ui.StatusText.Text = $runStatus }
            }
            # sign-in status bottom left: refresh as soon as the run has signed in
            if ($trim -match '^Connected to Microsoft Graph') { & $updateConnection }
            if ($line -match '(?i)^\s*(Export folder|Output|Saved to|Done\..*:)\s*:?\s*(.+)$' -and (Test-Path $Matches[2].Trim() -ErrorAction SilentlyContinue)) { $state.OutputFolder = $Matches[2].Trim() }

            $doneCount = @($rows | Where-Object { $_.State -eq 'done' }).Count
            $ui.RunProgress.Value = if ($rows.Count) { [math]::Min(99, 100 * ($doneCount + 0.5 * [int]($current -ge 0 -and $rows[$current].State -eq 'run')) / $rows.Count) } else { 50 }
            $ui.RunTitle.Text = "$label · $doneCount of $($rows.Count) done"
            if ($sw.ElapsedMilliseconds - $lastPump -gt 60) {
                $ui.RunElapsed.Text = & $updateTimes $rows (Get-Date) $sw.Elapsed.TotalSeconds
                $lastPump = $sw.ElapsedMilliseconds
                & $doEvents
            }
        }

        try {
            if ($rows.Count -and $request.Action -in 'UpdatePowerShell', 'InstallModules') { & $setRow $rows[0] 'run'; $current = 0 }
            $script:AutodocInGui = $true
            & $OnRun $request *>&1 | ForEach-Object { . $onItem $_ }
        }
        catch [System.OperationCanceledException] { $outcome = 'cancelled' }
        catch {
            if ($state.Cancel) { $outcome = 'cancelled' }
            else { $detail = Get-AutodocErrorDetail $_; $outcome = 'failed'; $errors++; $ui.RunLog.AppendText("$(Get-Date -Format 'HH:mm:ss')  ERROR: $detail`r`n"); Write-Host "ERROR: $detail" -ForegroundColor Red }
        }
        $script:AutodocInGui = $false
        $sw.Stop()
        # the window is always handed back, also when updating it after the run fails
        try {
        if ($pending) { $ui.RunLog.AppendText("$pending`r`n") }
        # the step that was running when the run failed or was cancelled is not shown as finished
        foreach ($r in $rows) { if ($r.State -eq 'run') { if ($outcome -ne 'done') { $r.Warn = $true; $r.Forced = $true }; & $setRow $r 'done' } }
        & $saveStepTimes $rows
        $doneCount = @($rows | Where-Object { $_.State -eq 'done' }).Count
        $took = "$([int][math]::Floor($sw.Elapsed.TotalMinutes)) min $($sw.Elapsed.Seconds) s"
        $ui.RunElapsed.Text = "Took $took"
        $ui.RunProgress.Value = 100
        $ui.RunTitle.Text = switch ($outcome) {
            'cancelled' { "$label · cancelled after $doneCount of $($rows.Count) steps" }
            'failed' { "$label · stopped with an error" }
            default { if ($errors) { "$label · finished with $errors error line(s) - see the log" } else { "$label · finished" } }
        }
        $state.Running = $false
        $ui.BtnRun.Visibility = & $vis $true; $ui.BtnRun.Content = 'Back'
        $ui.BtnCancel.Content = 'Close'; $ui.BtnCancel.IsEnabled = $true   # Cancel run turned it off
        $ui.StatusText.Text = "$(if ($outcome -eq 'done') { 'Finished' } elseif ($outcome -eq 'cancelled') { 'Cancelled' } else { 'Stopped' }) at $(Get-Date -Format 'HH:mm:ss') · $took"
        $state.ShowingResult = $true
        $state.RunGuardUntil = (Get-Date).AddMilliseconds(500)

        # where the result is
        if (-not $state.OutputFolder) {
            $state.OutputFolder = switch ($request.Action) {
                'ReportDocs' { if ($request.SourceFolder) { Join-Path $request.SourceFolder 'Report' } }
                default { if ($request.TargetFolder) { $request.TargetFolder } }
            }
            if (-not $state.OutputFolder -or -not (Test-Path $state.OutputFolder)) { $state.OutputFolder = (& $getExports | Select-Object -First 1).FullName }
        }
        if ($request.Action -eq 'CollectOnPrem') { & $setSection 'OnPrem' -SelectNewest }
        else { & $populateSource -SelectNewest:($request.Action -eq 'Collect' -and -not $request.TargetFolder) }
        & $updateConnection
        }
        catch { & $showError $_ }
        finally {
            if ($state.Running) {
                $state.Running = $false; $state.ShowingResult = $true
                $ui.BtnRun.Visibility = & $vis $true; $ui.BtnRun.Content = 'Back'
                $ui.BtnCancel.Content = 'Close'; $ui.BtnCancel.IsEnabled = $true
                try { & $updateConnection } catch { & $showError $_ }
            }
        }
    }

    $ui.BtnCopyLog.Add_Click({ try { [System.Windows.Clipboard]::SetText($ui.RunLog.Text); $ui.StatusText.Text = 'Log copied' } catch { } })
    $ui.BtnOpenOutput.Add_Click({ & $openPath $(if ($state.OutputFolder) { $state.OutputFolder } else { $ExportsRoot }) })

    # ------------------------------------------------------------------
    # Run / Back, Close / Cancel run
    # ------------------------------------------------------------------
    $ui.BtnRun.Add_Click({
        if ($state.Running) { return }
        if ($state.RunGuardUntil -and (Get-Date) -lt $state.RunGuardUntil) { return }
        if ($state.ShowingResult) { $state.ShowingResult = $false; & $selectPage $state.LastPage; & $updateLayout; return }
        $product = $state.Product
        if ($product -eq 'Start') { & $selectPage 'Entra'; return }
        $chosen = & $chosenSource
        $langSel = [string]$wordLang.SelectedItem
        $request = $null; $label = ''
        if ($product -eq 'OnPrem') {
            $parts = @(); foreach ($pp in @(@($ui.OnPremAD, 'AD'), @($ui.OnPremServer, 'Server'), @($ui.OnPremDhcp, 'Dhcp'), @($ui.OnPremDns, 'Dns'), @($ui.OnPremAdfs, 'Adfs'), @($ui.OnPremIis, 'Iis'), @($ui.OnPremWap, 'Wap'), @($ui.OnPremSharePoint, 'SharePoint'))) { if ($pp[0].IsChecked) { $parts += $pp[1] } }
            if (-not $parts) { $ui.StatusText.Text = 'Select at least one part.'; return }
            $split = { param($t) @("$t" -split '[,;\s]+' | Where-Object { $_ }) }
            $request = [pscustomobject]@{ Action = 'CollectOnPrem'; Parts = $parts; AdServer = "$($ui.OnPremAdServer.Text)".Trim()
                Servers = (& $split $ui.OnPremServers.Text); DhcpServers = (& $split $ui.OnPremDhcpServers.Text); DnsServers = (& $split $ui.OnPremDnsServers.Text); AdfsServers = (& $split $ui.OnPremAdfsServers.Text); IisServers = (& $split $ui.OnPremIisServers.Text)
                WapServers = (& $split $ui.OnPremWapServers.Text); SharePointServer = "$($ui.OnPremSharePointServer.Text)".Trim()
                Formats = @('Json', 'Csv', 'Excel') }
            & $runRequest $request 'On-premises · download data'
            return
        }
        if ($product -eq 'Generate') {
            $formats = @()
            if ($ui.DocExcel.IsChecked) { $formats += 'Excel' }
            if ($ui.DocSvg.IsChecked) { $formats += 'Svg' }
            if ($ui.DocWord.IsChecked) { $formats += 'Word' }
            if ($ui.DocHtml.IsChecked) { $formats += 'Html' }
            if (-not $formats) { $ui.StatusText.Text = 'Select at least one output.'; return }
            if (-not $chosen) { $ui.StatusText.Text = 'No export to build from - collect data first.'; return }
            $areas = @()
            if ($state.GenSection -eq 'OnPrem') {
                $areas = @(& $areasChosen)
                if (-not $areas.Count) { $ui.StatusText.Text = 'Select at least one area that has data in the chosen export.'; return }
            }
            $request = [pscustomobject]@{ Action = 'ReportDocs'; Formats = $formats; SourceFolder = $chosen; Areas = $areas; WordLanguage = $langSel; WordCompanyLogo = [string]$ui.WordCompanyLogo.Text; WordClientLogo = [string]$ui.WordClientLogo.Text }
            $label = if ($state.GenSection -eq 'OnPrem') { 'On-premises · generate documents' } else { 'Entra ID · generate documents' }
        }
        else {
            $selectedCollectors = @(foreach ($c in $checks) { if ($c.Box.IsChecked) { [string]$c.Box.Tag } })
            if (-not $selectedCollectors) { $ui.StatusText.Text = 'Select at least one section.'; return }
            $selectedFormats = @()
            if ($ui.ExportCsv.IsChecked) { $selectedFormats += 'Csv' }
            if ($ui.ExportJson.IsChecked) { $selectedFormats += 'Json' }
            if ($ui.ExportExcel.IsChecked) { $selectedFormats += 'Excel' }
            if (-not $selectedFormats) { $ui.StatusText.Text = 'Turn on at least one file format.'; return }
            $request = [pscustomobject]@{ Action = 'Collect'; Collectors = $selectedCollectors; Formats = $selectedFormats }
            $label = 'Entra ID · download data'
        }
        & $runRequest $request $label
    })

    $ui.BtnCancel.Add_Click({
        if ($state.Running) { $state.Cancel = $true; $ui.StatusText.Text = 'Cancelling - stops at the next step output…'; $ui.BtnCancel.IsEnabled = $false; return }
        $window.Close()
    })
    $window.Add_Closing({
        param($sender, $e)
        if ($state.Running) { $e.Cancel = $true; $state.Cancel = $true; $ui.StatusText.Text = 'Cancelling the run first - close again when it has stopped.' }
    })
    $ui.PageRunning.Add_IsVisibleChanged({ $ui.BtnCancel.IsEnabled = $true })

    # ------------------------------------------------------------------
    & $populateSource
    & $updateConnection
    & $updateSummary
    & $updateFiles
    & $selectPage 'Start'
    $window.Add_ContentRendered({ $script:AutodocGuiShown = $true })
    $null = $window.ShowDialog()
}
