function Export-OnPremServer {
    <#
        Windows servers: reads each server with CIM and the registry, on the
        server itself (this computer) or through PowerShell remoting (WinRM).
        Read-only. Datasets (one row per item, ComputerName first):
          ServerInfo        operating system, hardware, domain role, uptime
          ServerDisks       local disks with size and free space
          ServerNetwork     network adapters with IP, gateway and DNS servers
          ServerRoles       installed roles and features (Windows Server)
          ServerServices    services that start automatically or are running
          ServerUpdates     installed updates (Win32_QuickFixEngineering)
          ServerShares      shared folders
          ServerLocalAdmins members of the local Administrators group
          ServerSoftware    installed programs (uninstall keys in the registry)
        One server that cannot be reached is reported with the reason; the
        others continue. Returns the number of servers that failed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [string[]]$ComputerName = @(''),
        [pscredential]$Credential
    )

    $collect = {
        $role = @{ 0 = 'Standalone workstation'; 1 = 'Member workstation'; 2 = 'Standalone server'; 3 = 'Member server'; 4 = 'Backup domain controller'; 5 = 'Primary domain controller' }
        $os = Get-CimInstance -ClassName Win32_OperatingSystem -ErrorAction Stop
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $bios = Get-CimInstance -ClassName Win32_BIOS -ErrorAction SilentlyContinue
        $cpu = @(Get-CimInstance -ClassName Win32_Processor -ErrorAction SilentlyContinue)
        $tz = Get-CimInstance -ClassName Win32_TimeZone -ErrorAction SilentlyContinue
        $d = { param($v) if ($v) { ([datetime]$v).ToString('yyyy-MM-dd HH:mm') } else { '' } }
        $fqdn = if ($cs.Domain -and $cs.PartOfDomain) { "$($cs.DNSHostName).$($cs.Domain)" } else { "$($cs.DNSHostName)" }
        $info = [pscustomobject]@{
            Fqdn              = $fqdn
            Domain            = "$($cs.Domain)"
            DomainRole        = "$($role[[int]$cs.DomainRole])"
            OperatingSystem   = "$($os.Caption)"
            Version           = "$($os.Version)"
            BuildNumber       = "$($os.BuildNumber)"
            InstallDate       = & $d $os.InstallDate
            LastBootUpTime    = & $d $os.LastBootUpTime
            Manufacturer      = "$($cs.Manufacturer)"
            Model             = "$($cs.Model)"
            SerialNumber      = "$($bios.SerialNumber)"
            Processor         = $(if ($cpu.Count) { "$($cpu[0].Name)".Trim() } else { '' })
            Sockets           = $cpu.Count
            Cores             = [int](($cpu | Measure-Object -Property NumberOfCores -Sum).Sum)
            LogicalProcessors = [int]$cs.NumberOfLogicalProcessors
            MemoryGB          = [math]::Round([double]$cs.TotalPhysicalMemory / 1GB, 1)
            TimeZone          = "$($tz.Caption)"
            PowerShell        = "$($PSVersionTable.PSVersion)"
        }
        $disks = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter 'DriveType=3' -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ Drive = "$($_.DeviceID)"; Label = "$($_.VolumeName)"; FileSystem = "$($_.FileSystem)"; SizeGB = [math]::Round([double]$_.Size / 1GB, 1); FreeGB = [math]::Round([double]$_.FreeSpace / 1GB, 1) }
            })
        $net = @(Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter 'IPEnabled=True' -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ Adapter = "$($_.Description)"; IPAddress = (@($_.IPAddress) -join '; '); Subnet = (@($_.IPSubnet) -join '; '); Gateway = (@($_.DefaultIPGateway) -join '; ')
                    DnsServers = (@($_.DNSServerSearchOrder) -join '; '); DhcpEnabled = [bool]$_.DHCPEnabled; MacAddress = "$($_.MACAddress)" }
            })
        $roles = @()
        try { $roles = @(Get-CimInstance -ClassName Win32_ServerFeature -ErrorAction Stop | ForEach-Object { [pscustomobject]@{ Id = [int]$_.ID; Name = "$($_.Name)"; ParentId = [int]$_.ParentID } }) } catch { Write-Host "WARNING: Roles and features not read (Win32_ServerFeature is only on Windows Server): $($_.Exception.Message)" -ForegroundColor Yellow }
        $services = @(Get-CimInstance -ClassName Win32_Service -ErrorAction SilentlyContinue | Where-Object { $_.StartMode -eq 'Auto' -or $_.State -eq 'Running' } | ForEach-Object {
                [pscustomobject]@{ Name = "$($_.Name)"; DisplayName = "$($_.DisplayName)"; StartMode = "$($_.StartMode)"; State = "$($_.State)"; Account = "$($_.StartName)" }
            })
        $updates = @(Get-CimInstance -ClassName Win32_QuickFixEngineering -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ HotFixId = "$($_.HotFixID)"; Description = "$($_.Description)"; InstalledOn = & $d $_.InstalledOn; InstalledBy = "$($_.InstalledBy)" }
            })
        $shares = @(Get-CimInstance -ClassName Win32_Share -ErrorAction SilentlyContinue | ForEach-Object {
                [pscustomobject]@{ Name = "$($_.Name)"; Path = "$($_.Path)"; Description = "$($_.Description)"; Special = ([int64]$_.Type -ge 2147483648) }
            })
        $admins = @()
        if ([int]$cs.DomainRole -lt 4 -and (Get-Command -Name Get-LocalGroupMember -ErrorAction SilentlyContinue)) {
            try { $admins = @(Get-LocalGroupMember -SID 'S-1-5-32-544' -ErrorAction Stop | ForEach-Object { [pscustomobject]@{ Member = "$($_.Name)"; ObjectClass = "$($_.ObjectClass)"; Source = "$($_.PrincipalSource)" } }) } catch { Write-Host "WARNING: Local administrators not read: $($_.Exception.Message)" -ForegroundColor Yellow }
        }
        $soft = [System.Collections.Generic.List[object]]::new()
        foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall\*', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall\*') {
            foreach ($i in @(Get-ItemProperty -Path $k -ErrorAction SilentlyContinue)) {
                if (-not $i.DisplayName -or $i.SystemComponent -eq 1 -or $i.ParentKeyName) { continue }
                $soft.Add([pscustomobject]@{ Name = "$($i.DisplayName)"; Version = "$($i.DisplayVersion)"; Publisher = "$($i.Publisher)"; InstallDate = "$($i.InstallDate)" })
            }
        }
        [pscustomobject]@{
            Name = "$($cs.DNSHostName)"; Info = $info; Disks = $disks; Network = $net; Roles = $roles; Services = $services
            Updates = $updates; Shares = $shares; Admins = $admins; Software = @($soft | Sort-Object Name, Version -Unique)
        }
    }

    $sets = @{ ServerInfo = [System.Collections.Generic.List[object]]::new(); ServerDisks = [System.Collections.Generic.List[object]]::new(); ServerNetwork = [System.Collections.Generic.List[object]]::new()
        ServerRoles = [System.Collections.Generic.List[object]]::new(); ServerServices = [System.Collections.Generic.List[object]]::new(); ServerUpdates = [System.Collections.Generic.List[object]]::new()
        ServerShares = [System.Collections.Generic.List[object]]::new(); ServerLocalAdmins = [System.Collections.Generic.List[object]]::new(); ServerSoftware = [System.Collections.Generic.List[object]]::new() }
    $names = @($ComputerName | ForEach-Object { "$_".Trim() } | Select-Object -Unique)
    if (-not $names.Count) { $names = @('') }
    $failed = 0; $n = 0
    foreach ($c in $names) {
        $n++
        $label = if ($c) { $c } else { "$env:COMPUTERNAME (this computer)" }
        Write-Host "Progress: servers $n of $($names.Count) servers ($label)"
        try {
            $r = Invoke-OnPremCommand -ComputerName $c -ScriptBlock $collect -Credential $Credential
            $name = if ("$($r.Name)") { "$($r.Name)" } else { $label }
            foreach ($row in (Get-OnPremRows -Items $r.Info -ComputerName $name)) { $sets.ServerInfo.Add($row) }
            foreach ($pair in @(@('Disks', 'ServerDisks'), @('Network', 'ServerNetwork'), @('Roles', 'ServerRoles'), @('Services', 'ServerServices'), @('Updates', 'ServerUpdates'), @('Shares', 'ServerShares'), @('Admins', 'ServerLocalAdmins'), @('Software', 'ServerSoftware'))) {
                foreach ($row in (Get-OnPremRows -Items $r.($pair[0]) -ComputerName $name)) { $sets[$pair[1]].Add($row) }
            }
            Write-Host "  $($name): $("$($r.Info.OperatingSystem)") · $(@($r.Roles).Count) roles and features · $(@($r.Software).Count) programs" -ForegroundColor DarkGreen
        }
        catch { $failed++; Write-Host "ERROR: Server $($label): $(Get-AutodocErrorDetail $_)" -ForegroundColor Red }
    }
    foreach ($k in 'ServerInfo', 'ServerDisks', 'ServerNetwork', 'ServerRoles', 'ServerServices', 'ServerUpdates', 'ServerShares', 'ServerLocalAdmins', 'ServerSoftware') {
        Write-OnPremDataset -BaseName $k -Paths $Paths -Data $sets[$k]
    }
    $failed
}
