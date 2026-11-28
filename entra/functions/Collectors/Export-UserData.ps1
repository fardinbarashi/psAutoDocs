# Autodoc v1.0
function Export-UserData {
    <#
        Section 1.2.3 - Users + assigned licenses/plans, manager and auth methods.
        Requires User.Read.All and UserAuthenticationMethod.Read.All.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [hashtable]$LicenseRef,
        [Parameter(Mandatory)][hashtable]$GraphRef
    )

    $Section = 'Section 1.2.3 : User Data'
    try {
        Write-Host "Start $Section" -ForegroundColor Yellow

        # Fallback so license/plan resolution still works if the CSV reference
        # was not loaded (Graph lookups and GUID fallback still apply).
        if (-not $LicenseRef) {
            $LicenseRef = @{ SkuByGuid = @{}; SkuByStringId = @{}; PlanById = @{}; PlanByName = @{} }
        }

        Write-Host "Get User data... this can take a while for large tenants, please wait." -ForegroundColor Yellow

        $userProperties = @(
            'id','displayName','userPrincipalName','userType','mail','accountEnabled',
            'assignedLicenses','assignedPlans','onPremisesSyncEnabled','mobilePhone',
            'jobTitle','department','officeLocation','companyName'
        ) -join ','

        # a progress line per 1000 users while the pages arrive, so the terminal and the window show the work
        $readCount = 0
        $users = @(Get-MgUser -All -Property $userProperties -ExpandProperty "manager(`$select=id,userPrincipalName,displayName)" | ForEach-Object {
            $readCount++
            if ($readCount % 1000 -eq 0) { Write-Host "  Read $readCount users..." }
            $_
        })
        Write-Host "  Read $($users.Count) users in total."
        if ($users -isnot [System.Collections.IEnumerable] -or $users -is [string]) { $users = @($users) }

        # authentication methods: 20 users per Graph batch request instead of one call per user
        Write-Host "Get authentication methods ($($users.Count) users, 20 per Graph batch request)..."
        $authRequests = @($users | Where-Object { $_.Id } | ForEach-Object { [pscustomobject]@{ Id = "$($_.Id)"; Url = "/users/$($_.Id)/authentication/methods" } })
        $authResults = Invoke-AutodocGraphBatch -Requests $authRequests -ProgressLabel 'authentication methods' -ProgressUnit 'users'

        $processed = 0
        $userData = foreach ($userObject in $users) {
            $processed++
            if ($processed % 1000 -eq 0 -or $processed -eq $users.Count) { Write-Host "Progress: processing users $processed of $($users.Count) users" }

            $managerInfo = Get-ManagerInfo -User $userObject -Expanded   # read with -ExpandProperty manager above

            $licenseNames = @()
            foreach ($lic in $userObject.AssignedLicenses) {
                $resolved = Resolve-LicenseName -AssignedLicense $lic -LicenseRef $LicenseRef -GraphRef $GraphRef
                if ($resolved) { $licenseNames += $resolved }
            }

            $planNames = @()
            foreach ($plan in $userObject.AssignedPlans) {
                $resolved = Resolve-PlanName -AssignedPlan $plan -LicenseRef $LicenseRef -GraphRef $GraphRef -ExcludeRetired
                if ($resolved) { $planNames += $resolved }
            }

            $licenseNames = $licenseNames | Sort-Object -Unique
            $planNames    = $planNames    | Sort-Object -Unique

            $authInfo = ConvertTo-AutodocAuthMethodInfo -Result $authResults["$($userObject.Id)"] -UserName "$($userObject.UserPrincipalName)"

            [pscustomobject]@{
                Id                        = $userObject.Id
                DisplayName               = $userObject.DisplayName
                UserPrincipalName         = $userObject.UserPrincipalName
                UserType                  = $userObject.UserType
                UserCategory              = if ($userObject.UserType -eq 'Guest') { 'Guest' } else { 'Member' }
                Mail                      = $userObject.Mail
                AccountEnabled            = $userObject.AccountEnabled
                AccountStatus             = if ($userObject.AccountEnabled) { 'Enabled' } else { 'Disabled' }
                AssignedLicenses          = $licenseNames -join '; '
                AssignedPlans             = $planNames -join '; '
                AssignedLicenseCount      = $licenseNames.Count
                AssignedPlanCount         = $planNames.Count
                OnPremisesSyncEnabled     = $userObject.OnPremisesSyncEnabled
                MobilePhone               = $userObject.MobilePhone
                JobTitle                  = $userObject.JobTitle
                Department                = $userObject.Department
                CompanyName               = $userObject.CompanyName
                OfficeLocation            = $userObject.OfficeLocation
                Manager                   = $managerInfo.ManagerUserPrincipalName
                ManagerDisplayName        = $managerInfo.ManagerDisplayName
                ManagerId                 = $managerInfo.ManagerId
                AuthenticationMethods     = $authInfo.AuthenticationMethods
                AuthenticationMethodCount = $authInfo.AuthenticationMethodCount
            }
        }

        Write-Host ""
        Write-Host "Export User Information to files..."
        Export-InventoryData -Data $userData -BaseName 'UserInformation' -Paths $Paths

        Write-Host "Done. User Information collected: $(@($userData).Count)" -ForegroundColor DarkGreen
        Write-Host "End $Section" -ForegroundColor Green

        return @{ UserData = $userData }   # reused by Export-GroupData and the summary
    }
    catch {
        Write-Host "ERROR on $Section" -ForegroundColor Red
        Write-Host "ERROR:" (Get-AutodocErrorDetail $_)
    }
    finally { Write-AutodocGraphWarningSummary }
}
