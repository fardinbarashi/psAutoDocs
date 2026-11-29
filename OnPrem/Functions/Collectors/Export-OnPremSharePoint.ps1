function Export-OnPremSharePoint {
    <#
        SharePoint Server: reads the farm from one SharePoint server (this
        computer or through PowerShell remoting) with the SharePoint cmdlets
        (snap-in Microsoft.SharePoint.PowerShell, or the SharePointServer
        module in Subscription Edition). Read-only: only Get-SP* cmdlets.
        The account needs the Shell Admin role; through remoting the content
        databases are only reached with CredSSP, so run it on the SharePoint
        server itself when site collections are wanted.
        Datasets (ComputerName = the server that was read):
          SPFarm               build, configuration database, servers
          SPServers            servers in the farm with role and status
          SPWebApplications    web applications with URL, pool and authentication
          SPAlternateUrls      alternate access mappings
          SPContentDatabases   content databases with server, size and site count
          SPSites              site collections with owner, database and size
          SPServiceApplications service applications
          SPServiceInstances   services that are online, per server
          SPSolutions          farm solutions
          SPManagedAccounts    managed accounts
        Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string]$ComputerName = '',
        [pscredential]$Credential
    )

    $collect = {
        if (-not (Get-Command -Name Get-SPFarm -ErrorAction SilentlyContinue)) {
            $loaded = $false
            # SharePoint Server Subscription Edition has a module; 2016 and 2019 have the snap-in
            if (Get-Module -ListAvailable -Name SharePointServer) { Import-Module SharePointServer -ErrorAction Stop -WarningAction SilentlyContinue; $loaded = $true }
            if (-not $loaded) {
                try { Add-PSSnapin Microsoft.SharePoint.PowerShell -ErrorAction Stop; $loaded = $true }
                catch { throw "The SharePoint cmdlets are not on this server (snap-in Microsoft.SharePoint.PowerShell / module SharePointServer) - it is not a SharePoint server: $($_.Exception.Message)" }
            }
        }
        $d = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm') } else { '' } }
        $gb = { param($bytes) if ($bytes) { [math]::Round([double]$bytes / 1GB, 2) } else { 0 } }
        $notes = [System.Collections.Generic.List[string]]::new()
        $farm = Get-SPFarm -ErrorAction Stop
        $servers = @(Get-SPServer -ErrorAction Stop | Where-Object { "$($_.Role)" -ne 'Invalid' } | ForEach-Object {
                [pscustomobject]@{ Server = "$($_.Address)"; Role = "$($_.Role)"; Status = "$($_.Status)"; CompliantWithMinRole = "$($_.CompliantWithMinRole)" }
            })
        $farmRow = [pscustomobject]@{
            BuildVersion          = "$($farm.BuildVersion)"
            ConfigurationDatabase = "$($farm.Name)"
            DatabaseServer        = $(try { "$((Get-SPDatabase -ErrorAction Stop | Where-Object { "$($_.TypeName)" -match 'Configuration' } | Select-Object -First 1).NormalizedDataSource)" } catch { $notes.Add("Database server not read: $($_.Exception.Message)"); '' })
            Servers               = (@($servers | ForEach-Object { $_.Server }) -join '; ')
            FarmId                = "$($farm.Id)"
        }
        $webApps = @(Get-SPWebApplication -IncludeCentralAdministration -ErrorAction Stop)
        $wa = @(foreach ($w in $webApps) {
                [pscustomobject]@{
                    WebApplication   = "$($w.DisplayName)"
                    Url              = "$($w.Url)"
                    ApplicationPool  = "$($w.ApplicationPool.Name)"
                    PoolAccount      = "$($w.ApplicationPool.Username)"
                    ClaimsBased      = [bool]$w.UseClaimsAuthentication
                    CentralAdmin     = [bool]$w.IsAdministrationWebApplication
                    ContentDatabases = @($w.ContentDatabases).Count
                    MaxUploadMB      = $w.MaximumFileSize
                    RecycleBinDays   = $w.RecycleBinRetentionPeriod
                }
            })
        $aam = @(Get-SPAlternateURL -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ IncomingUrl = "$($_.IncomingUrl)"; Zone = "$($_.Zone)"; PublicUrl = "$($_.PublicUrl)" } })
        $cdb = @(Get-SPContentDatabase -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ Database = "$($_.Name)"; Server = "$($_.NormalizedDataSource)"; WebApplication = "$($_.WebApplication.DisplayName)"; Sites = [int]$_.CurrentSiteCount
                    MaxSites = [int]$_.MaximumSiteCount; SizeGB = & $gb $_.DiskSizeRequired; Status = "$($_.Status)" }
            })
        $sites = @()
        try {
            $sites = @(Get-SPSite -Limit All -ErrorAction Stop | ForEach-Object {
                    $row = [pscustomobject]@{ Url = "$($_.Url)"; Owner = "$($_.Owner.UserLogin)"; ContentDatabase = "$($_.ContentDatabase.Name)"; SizeGB = & $gb $_.Usage.Storage
                        LastModified = & $d $_.LastContentModifiedDate; Template = "$($_.RootWeb.WebTemplate)#$($_.RootWeb.Configuration)"; ReadOnly = [bool]$_.ReadOnly }
                    $_.Dispose()
                    $row
                })
        }
        catch { $notes.Add("Site collections not read: $($_.Exception.Message)") }
        $sa = @(Get-SPServiceApplication -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ ServiceApplication = "$($_.DisplayName)"; Type = "$($_.TypeName)"; Status = "$($_.Status)"; ApplicationPool = "$($_.ApplicationPool.Name)" } })
        $si = @(Get-SPServiceInstance -ErrorAction SilentlyContinue | Where-Object { "$($_.Status)" -eq 'Online' } | ForEach-Object { [pscustomobject]@{ Service = "$($_.TypeName)"; Server = "$($_.Server.Address)"; Status = "$($_.Status)" } })
        $sol = @(Get-SPSolution -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ Solution = "$($_.Name)"; Deployed = [bool]$_.Deployed; DeployedTo = (@($_.DeployedWebApplications | ForEach-Object { "$($_.Url)" }) -join '; ') } })
        $ma = @(Get-SPManagedAccount -ErrorAction SilentlyContinue | ForEach-Object { [pscustomobject]@{ Account = "$($_.UserName)"; AutomaticChange = [bool]$_.AutomaticChange; PasswordExpiration = & $d $_.PasswordExpiration } })
        [pscustomobject]@{ Name = "$env:COMPUTERNAME"; Farm = $farmRow; Servers = $servers; WebApps = $wa; Aam = $aam; ContentDbs = $cdb; Sites = $sites; ServiceApps = $sa; ServiceInstances = $si; Solutions = $sol; ManagedAccounts = $ma; Notes = @($notes) }
    }

    $label = if ($ComputerName) { $ComputerName } else { "$env:COMPUTERNAME (this computer)" }
    Write-Host "Reading the SharePoint farm on $label..."
    try { $r = Invoke-OnPremCommand -ComputerName $ComputerName -ScriptBlock $collect -Credential $Credential }
    catch { Write-Host "ERROR: SharePoint Server on $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red; return 1 }
    $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
    foreach ($note in @($r.Notes)) { Write-Host "WARNING: $note" -ForegroundColor Yellow }
    $map = [ordered]@{ Farm = 'SPFarm'; Servers = 'SPServers'; WebApps = 'SPWebApplications'; Aam = 'SPAlternateUrls'; ContentDbs = 'SPContentDatabases'; Sites = 'SPSites'
        ServiceApps = 'SPServiceApplications'; ServiceInstances = 'SPServiceInstances'; Solutions = 'SPSolutions'; ManagedAccounts = 'SPManagedAccounts' }
    foreach ($k in $map.Keys) { Write-OnPremDataset -BaseName $map[$k] -Paths $Paths -Data @(Get-OnPremRows -Items $r.$k -ComputerName $name) }
    Write-Host "  $($name): SharePoint $("$($r.Farm.BuildVersion)") · $(@($r.WebApps).Count) web applications · $(@($r.Sites).Count) site collections" -ForegroundColor DarkGreen
    0
}
