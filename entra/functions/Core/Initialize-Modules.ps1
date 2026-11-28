# Autodoc v1.0
function Initialize-Modules {
    <#
        Makes sure every module the script needs is installed, then imports them.

        1. Check: every module is checked first, without installing anything.
           Microsoft.Graph* modules: -TargetGraphVersion is the lowest version
           accepted. All Graph modules must be the same version (they share
           Microsoft.Graph.Authentication), so the highest version that is at
           least -TargetGraphVersion and installed for Microsoft.Graph.Authentication
           is used for all of them. A Graph module already loaded in the session
           decides the version. Other modules only need to be installed.
        2. Ask once: if something is missing or has the wrong version, the list is
           shown and you choose
             [A] install all
             [S] select - answer Y/N per module
             [N] install nothing and continue
        3. Install what was chosen (CurrentUser scope). A Graph module is
           installed in the version chosen in step 1, next to any other versions.
        4. Import every module.
        Before step 1:
        - Windows PowerShell 5.1: Graph is capped at -MaxGraphVersionDesktop
          (2.33.0); newer Graph versions installed are offered for removal
          (a "no" is remembered in the user profile and not asked again).
        - PowerShell 7: capped at -MaxGraphVersion. When the PowerShell Gallery
          has a newer Graph release (up to that cap) the update is offered
          ONCE per release. The answer is kept in the user profile
          (%LOCALAPPDATA%\Autodoc\GraphUpdateAnswer.txt), so it survives a new
          Autodoc folder. Yes: every Graph module is installed in that version;
          a module that could not be installed is completed at the next run
          without asking again. No: not asked again for that release.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string[]]$RequiredModules,
        [Parameter(Mandatory)][version]$TargetGraphVersion,
        # highest Graph version used (a newer release with a known fault is skipped)
        [version]$MaxGraphVersion = '99.0',
        # highest Graph version in Windows PowerShell 5.1 (see below)
        [version]$MaxGraphVersionDesktop = '2.33.0'
    )

    # Windows PowerShell 5.1: Graph 2.34 and later need newer support assemblies (for example
    # System.Threading.Tasks.Extensions 4.2.1.0 and Azure.Core 1.51 in 2.39.0; 2.33.0 uses 4.2.0.1 and
    # 1.44). Windows PowerShell keeps the first copy of an assembly that something loaded (the VS Code
    # PowerShell extension, Az.Accounts, ExchangeOnlineManagement), and the import then fails with
    # "Method 'GetTokenAsync' ... does not have an implementation"
    # (github.com/microsoftgraph/msgraph-sdk-powershell/issues/3479). 2.33.0 is the last version that
    # works there; PowerShell 7 loads them separately and is not affected.
    $isDesktop = (Get-AutodocPsEdition) -eq 'Desktop'
    if ($isDesktop -and $MaxGraphVersionDesktop -lt $MaxGraphVersion) { $MaxGraphVersion = $MaxGraphVersionDesktop }

    # Windows PowerShell 5.1 counts functions per scope (default 4096); the
    # modules are imported from this scope, so raise the limit here as well.
    if ($isDesktop) { $MaximumFunctionCount = 32768; $MaximumVariableCount = 32768 }

    Write-Host "-> Checking required modules..."

    # ---- the Graph version to use: at least $TargetGraphVersion, the same for every Graph module ----
    # What this PowerShell process has already loaded counts, not only Get-Module: .NET keeps an assembly
    # after Remove-Module, so a Graph version loaded by an earlier run (or a reused VS Code / ISE session)
    # decides the version until PowerShell is restarted.
    $graphModsAll = @($RequiredModules | Where-Object { $_ -like 'Microsoft.Graph*' })
    if ($isDesktop -and $graphModsAll.Count -and -not (Get-Module -Name Microsoft.Graph.Authentication)) {
        # newer versions installed next to 2.33.0 are not used, but anything that auto-loads a Graph
        # cmdlet picks the newest one; removing them keeps Windows PowerShell on the working version
        $tooNew = @(foreach ($m in @($graphModsAll + 'Microsoft.Graph.Authentication' | Select-Object -Unique)) {
                Get-Module -ListAvailable -Name $m | Where-Object { $_.Version -gt $MaxGraphVersion } | ForEach-Object { [pscustomobject]@{ Name = $m; Version = $_.Version } }
            })
        $tooNew = @($tooNew | Sort-Object Name, Version -Unique)
        $vers = (@($tooNew | ForEach-Object { "$($_.Version)" } | Select-Object -Unique) -join ', ')
        # a "no" is kept in the user profile (a new Autodoc folder does not bring the question back)
        $keepFile = if ($env:LOCALAPPDATA) { Join-Path (Join-Path $env:LOCALAPPDATA 'Autodoc') 'GraphKeepNewer.txt' } else { Join-Path (Join-Path $HOME '.autodoc') 'GraphKeepNewer.txt' }
        $kept = ''; try { if (Test-Path -LiteralPath $keepFile) { $kept = (Get-Content -LiteralPath $keepFile -Raw).Trim() } } catch { }
        if ($tooNew.Count -and $kept -eq $vers) {
            Write-Host "   Microsoft Graph $vers is installed but not used in Windows PowerShell 5.1 - Autodoc imports $MaxGraphVersion." -ForegroundColor DarkGray
        }
        elseif ($tooNew.Count) {
            Write-Host ""
            Write-Host "-> Microsoft Graph $vers is installed. In Windows PowerShell 5.1 only $MaxGraphVersion works (newer versions fail at import or sign-in)." -ForegroundColor Yellow
            $a = Read-AutodocAnswer -Prompt "Remove Microsoft Graph $vers ($($tooNew.Count) modules) and keep $($MaxGraphVersion)? (Y/N)"
            if ($a -in 'Y', 'J') {
                foreach ($t in $tooNew) {
                    try { Uninstall-Module -Name $t.Name -RequiredVersion $t.Version -Force -ErrorAction Stop; Write-Host "   Removed $($t.Name) $($t.Version)" -ForegroundColor DarkGreen }
                    catch { Write-Host "   Could not remove $($t.Name) $($t.Version): $($_.Exception.Message) (installed for all users? then run PowerShell as administrator once)" -ForegroundColor Yellow }
                }
            }
            else {
                try { New-Item -ItemType Directory -Path (Split-Path $keepFile) -Force | Out-Null; Set-Content -LiteralPath $keepFile -Value $vers -Encoding ASCII } catch { }
                Write-Host "   Kept - you are not asked again. Autodoc still imports $MaxGraphVersion explicitly." -ForegroundColor DarkGray
            }
        }
    }

    $asmVersion = { param($name) @([AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq $name } | ForEach-Object { $_.GetName().Version }) | Sort-Object -Descending | Select-Object -First 1 }
    $loadedAuth = @(Get-Module -Name Microsoft.Graph.Authentication | Sort-Object Version -Descending)
    $loadedAsm = & $asmVersion 'Microsoft.Graph.Authentication'
    $loadedVersion = if ($loadedAuth.Count) { $loadedAuth[0].Version } elseif ($loadedAsm) { [version]"$($loadedAsm.Major).$($loadedAsm.Minor).$($loadedAsm.Build)" } else { $null }
    $graphVersion = $TargetGraphVersion
    if ($loadedVersion) {
        # an assembly already loaded cannot be swapped: use its version when it is new enough
        if ($loadedVersion -ge $TargetGraphVersion) { $graphVersion = $loadedVersion }
        Write-Host "   Microsoft Graph $loadedVersion is already loaded in this PowerShell session - it is used until PowerShell is restarted." -ForegroundColor DarkGray
    }
    else {
        $authVersions = @(Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | ForEach-Object { $_.Version } | Where-Object { $_ -ge $TargetGraphVersion -and $_ -le $MaxGraphVersion } | Sort-Object -Descending -Unique)
        $graphMods = @($RequiredModules | Where-Object { $_ -like 'Microsoft.Graph*' })
        # the highest version every Graph module has; else the highest Microsoft.Graph.Authentication has (the rest are installed in it)
        $common = $authVersions | Where-Object { $v = $_; -not @($graphMods | Where-Object { -not (Get-Module -ListAvailable -Name $_ | Where-Object { $_.Version -eq $v }) }).Count } | Select-Object -First 1
        if ($common) { $graphVersion = $common } elseif ($authVersions.Count) { $graphVersion = $authVersions[0] }
    }
    # ---- Graph update: asked once per release, the answer is remembered ----
    $graphMods = @($RequiredModules | Where-Object { $_ -like 'Microsoft.Graph*' })
    if ($graphMods.Count -and -not $loadedVersion) {
        $answerFile = if ($env:LOCALAPPDATA) { Join-Path (Join-Path $env:LOCALAPPDATA 'Autodoc') 'GraphUpdateAnswer.txt' } else { Join-Path (Join-Path $HOME '.autodoc') 'GraphUpdateAnswer.txt' }
        $saved = $null   # @{ Version; Answer }
        try {
            if (Test-Path -LiteralPath $answerFile) {
                $line = (Get-Content -LiteralPath $answerFile -Raw).Trim()
                if ($line -match '^([\d\.]+)=([YN])$') { $saved = @{ Version = [version]$Matches[1]; Answer = $Matches[2] } }
            }
        } catch { }
        $updateTo = $null
        if ($saved -and $saved.Answer -eq 'Y' -and $saved.Version -gt $graphVersion -and $saved.Version -le $MaxGraphVersion) {
            # yes was answered before, but not every module got the version yet: complete it without asking
            $updateTo = $saved.Version
            Write-Host "   Completing the Microsoft Graph update to $updateTo you accepted before..." -ForegroundColor DarkGray
        }
        elseif ($graphVersion -lt $MaxGraphVersion) {
            $latest = $null
            # only with the NuGet provider in place: Find-Module would otherwise stop and ask to install it
            $hasNuGet = $false
            try { $hasNuGet = [bool](Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue) } catch { }
            if ($hasNuGet) {
                try {
                    $latest = @(Find-Module -Name Microsoft.Graph.Authentication -Repository PSGallery -AllVersions -ErrorAction Stop |
                        ForEach-Object { try { [version]"$($_.Version)" } catch { } } | Where-Object { $_ -and $_ -le $MaxGraphVersion } | Sort-Object -Descending)[0]
                }
                catch { Write-Host "   Could not check the PowerShell Gallery for a newer Microsoft Graph: $(Get-AutodocErrorDetail $_)" -ForegroundColor DarkGray }
            }
            if ($latest -and $latest -gt $graphVersion) {
                if ($saved -and $saved.Version -eq $latest) {
                    Write-Host "   Microsoft Graph $latest is available - you chose to stay on $graphVersion (not asked again for $latest)." -ForegroundColor DarkGray
                }
                else {
                    Write-Host ""
                    Write-Host "-> Microsoft Graph $latest is available in the PowerShell Gallery (installed: $graphVersion). You are asked once for this version." -ForegroundColor Yellow
                    $a = Read-AutodocAnswer -Prompt "Update all $($graphMods.Count) Graph modules to $($latest)? (Y/N)"
                    $ans = if ($a -in 'Y', 'J') { 'Y' } else { 'N' }
                    try { New-Item -ItemType Directory -Path (Split-Path $answerFile) -Force | Out-Null; Set-Content -LiteralPath $answerFile -Value "$latest=$ans" -Encoding ASCII }
                    catch { Write-Host "   Could not save the answer ($(Get-AutodocErrorDetail $_)) - you may be asked again." -ForegroundColor Yellow }
                    if ($ans -eq 'Y') { $updateTo = $latest }
                    else { Write-Host "   Staying on $graphVersion. You are asked again only when a newer version than $latest is out." -ForegroundColor DarkGray }
                }
            }
        }
        if ($updateTo) {
            foreach ($m in $graphMods) {
                if (Get-Module -ListAvailable -Name $m | Where-Object { $_.Version -eq $updateTo }) { continue }
                Write-Host "   Installing $m $updateTo..." -ForegroundColor Yellow
                try { Install-Module -Name $m -RequiredVersion $updateTo -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop }
                catch { Write-Host "   Failed to install $m $updateTo : $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
            }
            # check what is really installed now
            $missing = @($graphMods | Where-Object { $mm = $_; -not (Get-Module -ListAvailable -Name $mm | Where-Object { $_.Version -eq $updateTo }) })
            if (-not $missing.Count) {
                $graphVersion = $updateTo
                Write-Host "   All $($graphMods.Count) Graph modules are $updateTo." -ForegroundColor DarkGreen
            }
            else {
                Write-Host "   Microsoft Graph $updateTo is still missing for: $($missing -join ', ')" -ForegroundColor Yellow
                Write-Host "   Autodoc uses $graphVersion this time and completes the update at the next run (no question)." -ForegroundColor Yellow
            }
        }
    }
    $skipped = @(Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Where-Object { $_.Version -gt $MaxGraphVersion } | ForEach-Object { "$($_.Version)" } | Select-Object -Unique)
    if ($skipped.Count) { Write-Host "   Installed but not used (known sign-in fault): Microsoft Graph $($skipped -join ', ')" -ForegroundColor DarkGray }
    Write-Host "   Microsoft Graph modules: version $graphVersion (at least $TargetGraphVersion, at most $MaxGraphVersion)" -ForegroundColor DarkGray

    # ---- 1. check everything first ----
    $todo = [System.Collections.Generic.List[object]]::new()
    foreach ($module in $RequiredModules) {
        $installed = @(Get-Module -ListAvailable -Name $module | Sort-Object Version -Descending)
        $isGraph   = $module -like 'Microsoft.Graph*'
        $status = if (-not $installed) { 'Missing' }
                  elseif ($isGraph -and -not ($installed | Where-Object { $_.Version -eq $graphVersion })) { 'WrongVersion' }
                  else { 'OK' }
        if ($status -eq 'OK') {
            Write-Host ("   {0,-55} OK ({1})" -f $module, $(if ($isGraph) { $graphVersion } else { $installed[0].Version })) -ForegroundColor DarkGreen
            continue
        }
        $todo.Add([pscustomobject]@{
            Module    = $module
            IsGraph   = $isGraph
            Status    = $status
            Installed = (@($installed.Version | Select-Object -Unique) -join ', ')
            Target    = $(if ($isGraph) { "$graphVersion" } else { 'latest' })
        })
    }

    # ---- 2. ask once ----
    if ($todo.Count -gt 0) {
        Write-Host ""
        Write-Host "-> $($todo.Count) module(s) need to be installed:" -ForegroundColor Yellow
        foreach ($t in $todo) {
            $what = if ($t.Status -eq 'Missing') { 'missing' } else { "installed $($t.Installed), needs $($t.Target)" }
            Write-Host ("   {0,-55} {1}" -f $t.Module, $what) -ForegroundColor Yellow
        }
        Write-Host ""
        $choice = Read-AutodocAnswer -Prompt 'Install? [A] All  [S] Select per module  [N] None' -Pattern '^[ASNJ]$'
        if ($choice -eq 'J') { $choice = 'A' }   # Swedish "ja" = all

        $chosen = switch ($choice) {
            'A' { @($todo) }
            'N' { @() }
            'S' {
                @(foreach ($t in $todo) {
                    $a = Read-AutodocAnswer -Prompt "Install $($t.Module) ($($t.Target))? (Y/N)"
                    if ($a -in 'Y', 'J') { $t }
                })
            }
        }
        $skipped = @($todo | Where-Object { $chosen -notcontains $_ })
        foreach ($s in $skipped) { Write-Host "   Skipped: $($s.Module) - parts of the script that need it may fail." -ForegroundColor DarkYellow }

        # ---- 3. install what was chosen ----
        $i = 0
        foreach ($t in $chosen) {
            $i++
            Write-Host "`n-> [$i/$($chosen.Count)] Installing $($t.Module) ($($t.Target))..." -ForegroundColor Yellow
            try {
                if ($t.IsGraph) {
                    # installed next to other versions; the import below picks this version
                    Install-Module -Name $t.Module -RequiredVersion $graphVersion -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                }
                else {
                    Install-Module -Name $t.Module -Scope CurrentUser -Force -AllowClobber -ErrorAction Stop
                }
                Write-Host "   Installed." -ForegroundColor DarkGreen
            }
            catch {
                Write-Host "   Failed to install $($t.Module): $($_.Exception.Message)" -ForegroundColor Red
                Write-Host "   Continuing script..." -ForegroundColor Yellow
            }
        }
    }

    # ---- 4. import ----
    Write-Host ""
    Write-Host "-> Importing modules..."
    # A Graph module of another version already loaded in this PowerShell session cannot be swapped
    # (.NET keeps its assembly), and every Graph cmdlet then fails with "Could not load file or
    # assembly 'Microsoft.Graph.Authentication ...'". Say so instead of failing later.
    if ($loadedVersion -and $loadedVersion -gt $MaxGraphVersion) {
        Write-Host "   Microsoft Graph $loadedVersion is already loaded in this PowerShell session; versions above $MaxGraphVersion fail at sign-in." -ForegroundColor Red
        Write-Host "   Close this PowerShell window and start Autodoc in a new one." -ForegroundColor Red
    }
    if ($loadedVersion -and $loadedVersion -lt $TargetGraphVersion) {
        Write-Host "   Microsoft.Graph.Authentication $loadedVersion is already loaded in this PowerShell session, but Autodoc needs at least $TargetGraphVersion." -ForegroundColor Red
        Write-Host "   Close this PowerShell window and start Autodoc in a new one - the Graph cmdlets fail otherwise." -ForegroundColor Red
    }
    # MSAL (Microsoft.Identity.Client) loaded by another module (Az, ExchangeOnlineManagement, an older
    # Graph) that is older than the one this Graph version ships with makes Connect-MgGraph fail with
    # "Method 'RefreshCacheAsync' ... does not have an implementation".
    try {
        $msalLoaded = [AppDomain]::CurrentDomain.GetAssemblies() | Where-Object { $_.GetName().Name -eq 'Microsoft.Identity.Client' } | Select-Object -First 1
        $authBase = (Get-Module -ListAvailable -Name Microsoft.Graph.Authentication | Where-Object { $_.Version -eq $graphVersion } | Select-Object -First 1).ModuleBase
        $msalFile = if ($authBase) { Get-ChildItem -Path $authBase -Recurse -Filter 'Microsoft.Identity.Client.dll' -ErrorAction SilentlyContinue | Select-Object -First 1 } else { $null }
        if ($msalLoaded -and $msalFile) {
            $need = [System.Reflection.AssemblyName]::GetAssemblyName($msalFile.FullName).Version
            $have = $msalLoaded.GetName().Version
            if ($have -lt $need) {
                Write-Host "   Microsoft.Identity.Client $have is already loaded (from $($msalLoaded.Location))," -ForegroundColor Red
                Write-Host "   but Microsoft Graph $graphVersion needs $need. Sign-in will fail: close PowerShell and start Autodoc in a new window" -ForegroundColor Red
                Write-Host "   (in VS Code: PowerShell: Restart Session), before any other module (Az, ExchangeOnlineManagement) is loaded." -ForegroundColor Red
            }
        }
    } catch { }
    foreach ($module in $RequiredModules) {
        try {
            if ($module -like 'Microsoft.Graph*' -and (Get-Module -ListAvailable -Name $module | Where-Object { $_.Version -eq $graphVersion })) {
                Import-Module $module -RequiredVersion $graphVersion -ErrorAction Stop
            }
            else { Import-Module $module -ErrorAction Stop }
            Write-Host "   $module" -ForegroundColor DarkGreen
        }
        catch {
            Write-Host "   Could not import $module : $($_.Exception.Message)" -ForegroundColor Red
            Write-Host "   Continuing script..." -ForegroundColor Yellow
        }
    }

    Write-Host "`nAll module checks completed!" -ForegroundColor Green
}
