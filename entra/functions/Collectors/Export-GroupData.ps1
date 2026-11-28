# Autodoc v1.0
function Export-GroupData {
    <#
        Section 1.3 - Groups with owners, members, role assignments, licenses,
        welcome-email status and summary counts.
        Requires Group.Read.All, Directory.Read.All and RoleManagement.Read.Directory.

        -UserData is the output of Export-UserData; it seeds a lookup so member
        enrichment avoids re-querying users already collected.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][hashtable]$Paths,
        [hashtable]$LicenseRef,
        [Parameter(Mandatory)][hashtable]$GraphRef,
        $UserData
    )

    $Section = 'Section 1.3 : Groups data'
    try {
        Write-Host "Start $Section" -ForegroundColor Yellow

        if (-not $LicenseRef) {
            $LicenseRef = @{ SkuByGuid = @{}; SkuByStringId = @{}; PlanById = @{}; PlanByName = @{} }
        }

        Write-Host "Get Groups data..."
        $entraGroups = Get-MgGroup -All -PageSize 999 -Property @(
            "id", "displayName", "description", "createdDateTime",
            "groupTypes", "mailEnabled", "securityEnabled", "mailNickname",
            "visibility", "membershipRule", "membershipRuleProcessingState",
            "isAssignableToRole", "resourceProvisioningOptions",
            "onPremisesSyncEnabled", "assignedLicenses"
        )

        Write-Host "Build group basic information..."
        $groupBasicInfo = [pscustomobject]@{
            TotalGroups      = $entraGroups.Count
            M365Groups       = ($entraGroups | Where-Object { $_.GroupTypes -contains "Unified" }).Count
            SecurityGroups   = ($entraGroups | Where-Object { $_.SecurityEnabled -eq $true }).Count
            DynamicGroups    = ($entraGroups | Where-Object { $null -ne $_.MembershipRule -and $_.MembershipRule.Trim().Length -gt 0 }).Count
            CloudGroups      = ($entraGroups | Where-Object { $_.OnPremisesSyncEnabled -ne $true }).Count
            OnPremisesGroups = ($entraGroups | Where-Object { $_.OnPremisesSyncEnabled -eq $true }).Count
        }

        Write-Host "Building user details lookup for group membership processing..." -ForegroundColor Yellow
        $userDetailsLookup = @{}
        foreach ($u in $UserData) {
            $userDetailsLookup[$u.Id] = [pscustomobject]@{
                Id                 = $u.Id
                DisplayName        = $u.DisplayName
                UserPrincipalName  = $u.UserPrincipalName
                Department         = $u.Department
                OfficeLocation     = $u.OfficeLocation
                Manager            = $u.Manager
                ManagerDisplayName = $u.ManagerDisplayName
            }
        }

        # ---- everything per group read with Graph batch requests (20 per call) instead of 5-6 calls per group ----
        $groups = @($entraGroups | Where-Object { $_.Id })
        $roleNames = @{}
        try { foreach ($d in @(Get-MgRoleManagementDirectoryRoleDefinition -All -ErrorAction Stop)) { if ($d.Id) { $roleNames["$($d.Id)"] = $d.DisplayName } } }
        catch { Write-AutodocGraphWarning -Kind 'role definitions (role ids are shown instead of names)' -ErrorRecord $_ }

        Write-Host "Get owners, memberships, roles, applications and members of $($groups.Count) groups (Graph batch requests)..."
        $requests = [System.Collections.Generic.List[object]]::new()
        foreach ($g in $groups) {
            $gid = "$($g.Id)"
            $requests.Add([pscustomobject]@{ Id = "o|$gid"; Url = "/groups/$gid/owners" })
            $requests.Add([pscustomobject]@{ Id = "m|$gid"; Url = "/groups/$gid/memberOf" })
            $requests.Add([pscustomobject]@{ Id = "r|$gid"; Url = "/roleManagement/directory/roleAssignments?`$filter=$([uri]::EscapeDataString("principalId eq '$gid'"))" })
            $requests.Add([pscustomobject]@{ Id = "a|$gid"; Url = "/groups/$gid/appRoleAssignments" })
            $requests.Add([pscustomobject]@{ Id = "u|$gid"; Url = "/groups/$gid/members?`$top=999" })
        }
        $details = Invoke-AutodocGraphBatch -Requests $requests.ToArray() -ProgressLabel 'group details' -ProgressUnit 'requests' -ProgressEvery 1000

        # welcome e-mail (autoSubscribeNewMembers) is on the beta group, Microsoft 365 groups only
        $unified = @($groups | Where-Object { $_.GroupTypes -contains 'Unified' })
        $welcome = @{}
        if ($unified.Count) {
            Write-Host "Get the welcome e-mail setting of $($unified.Count) Microsoft 365 groups (Graph batch requests)..."
            $welcome = Invoke-AutodocGraphBatch -Requests @($unified | ForEach-Object { [pscustomobject]@{ Id = "$($_.Id)"; Url = "/groups/$($_.Id)" } }) -ApiVersion 'beta' -ProgressLabel 'welcome e-mail settings' -ProgressUnit 'groups' -ProgressEvery 500
        }

        # members that are not in the user data (as before: read once, then reused)
        $missing = [System.Collections.Generic.HashSet[string]]::new()
        foreach ($g in $groups) {
            foreach ($uid in (Get-AutodocGroupMemberUserIds -Result $details["u|$($g.Id)"])) { if ($uid -and -not $userDetailsLookup.ContainsKey($uid)) { [void]$missing.Add($uid) } }
        }
        if ($missing.Count) {
            Write-Host "Get $($missing.Count) group members that are not in the user data (Graph batch requests)..."
            $sel = "?`$select=id,displayName,userPrincipalName,department,officeLocation&`$expand=manager(`$select=id,userPrincipalName,displayName)"
            $extra = Invoke-AutodocGraphBatch -Requests @($missing | ForEach-Object { [pscustomobject]@{ Id = $_; Url = "/users/$_$sel" } }) -ProgressLabel 'extra group members' -ProgressUnit 'users' -ProgressEvery 500
            foreach ($uid in $missing) {
                $res = $extra[$uid]
                if ($res -and -not $res.Error -and $res.Body) { $userDetailsLookup[$uid] = ConvertFrom-AutodocUserDetail -Body $res.Body }
                else { Write-AutodocGraphWarning -Kind 'group member users (left out of the member list)' -Target $uid -ErrorRecord $(if ($res) { "$($res.Error)" } else { 'No answer from Microsoft Graph.' }) }
            }
        }

        Write-Host "Build group data information..."
        $allGroupsCsv     = [System.Collections.Generic.List[object]]::new()
        $allGroupMembers  = [System.Collections.Generic.List[object]]::new()
        $groupWelcomeMail = [System.Collections.Generic.List[object]]::new()
        $processed = 0

        foreach ($entraGroup in $groups) {
            $processed++
            if ($processed % 500 -eq 0 -or $processed -eq $groups.Count) { Write-Host "Progress: building group rows $processed of $($groups.Count) groups" }
            $gid = "$($entraGroup.Id)"

            $isDynamic = $null -ne $entraGroup.MembershipRule -and $entraGroup.MembershipRule.Trim().Length -gt 0
            if     ($isDynamic)                                 { $groupCategory = "Dynamic" }
            elseif ($entraGroup.GroupTypes -contains "Unified") { $groupCategory = "M365" }
            elseif ($entraGroup.SecurityEnabled)                { $groupCategory = "Security" }
            else                                                { $groupCategory = "Other" }

            $source          = Get-GroupSource -OnPremisesSyncEnabled $entraGroup.OnPremisesSyncEnabled
            $owners          = ConvertFrom-AutodocGroupOwners -Result $details["o|$gid"] -GroupId $gid
            $memberOfInfo    = ConvertFrom-AutodocGroupMemberOf -Result $details["m|$gid"] -GroupId $gid
            $roleAssignments = ConvertFrom-AutodocGroupRoles -Result $details["r|$gid"] -GroupId $gid -RoleNameLookup $roleNames
            $applications    = ConvertFrom-AutodocGroupApps -Result $details["a|$gid"] -GroupId $gid
            $licenses        = Get-GroupLicenseNames -Group $entraGroup -LicenseRef $LicenseRef -GraphRef $GraphRef
            $ownerUpns       = ($owners | Where-Object { $_.UserPrincipalName } | Select-Object -ExpandProperty UserPrincipalName) -join "; "

            # NOTE: don't use "= if (...) { ... } else { @() }" here - an empty array
            # returned from an if-block unrolls to $null. Assign explicitly instead.
            $groupTypesArr = @()
            if ($entraGroup.GroupTypes) { $groupTypesArr = @($entraGroup.GroupTypes) }
            $members = @(ConvertFrom-AutodocGroupMembers -Result $details["u|$gid"] -GroupId $gid -GroupDisplayName $entraGroup.DisplayName -UserDetailsLookup $userDetailsLookup)
            foreach ($m in $members) { $allGroupMembers.Add($m) }
            $memberCount = $members.Count

            $welcomeEnabled = ConvertFrom-AutodocGroupWelcome -Result $welcome[$gid] -GroupId $gid -GroupTypes $groupTypesArr
            $welcomeStatus  = if ($null -eq $welcomeEnabled) { 'N/A' }
                              elseif ($welcomeEnabled)       { 'Yes' }
                              else                           { 'No' }

            $groupWelcomeMail.Add([pscustomobject]@{
                GroupId             = $entraGroup.Id
                GroupDisplayName    = $entraGroup.DisplayName
                GroupType           = $groupCategory
                WelcomeEmailEnabled = $welcomeStatus
                MemberCount         = $memberCount
            })

            $allGroupsCsv.Add([pscustomobject]@{
                Id                                   = $entraGroup.Id
                DisplayName                          = $entraGroup.DisplayName
                Description                          = $entraGroup.Description
                Source                               = $source
                GroupCategory                        = $groupCategory
                CreatedDateTime                      = $entraGroup.CreatedDateTime
                GroupTypes                           = ($entraGroup.GroupTypes -join "; ")
                MailEnabled                          = $entraGroup.MailEnabled
                SecurityEnabled                      = $entraGroup.SecurityEnabled
                MailNickname                         = $entraGroup.MailNickname
                Visibility                           = $entraGroup.Visibility
                IsAssignableToRole                   = $entraGroup.IsAssignableToRole
                DynamicGroupMembershipRule           = $entraGroup.MembershipRule
                DynamicMembershipRuleProcessingState = $entraGroup.MembershipRuleProcessingState
                ResourceProvisioningOptions          = ($entraGroup.ResourceProvisioningOptions -join "; ")
                OnPremisesSyncEnabled                = $entraGroup.OnPremisesSyncEnabled
                Owners                               = $ownerUpns
                Licenses                             = $licenses
                RolesAndAdministrators               = $roleAssignments
                AdministrativeUnits                  = $memberOfInfo.AdministrativeUnits
                GroupMemberships                     = $memberOfInfo.GroupMemberships
                Applications                         = $applications
                MemberCount                          = $memberCount
                WelcomeEmailEnabled                  = $welcomeStatus
            })
        }
        $allGroupsCsv     = $allGroupsCsv.ToArray()
        $allGroupMembers  = $allGroupMembers.ToArray()
        $groupWelcomeMail = $groupWelcomeMail.ToArray()

        Write-Host "Export group summary information to files..."
        Export-InventoryData -Data $groupBasicInfo -BaseName 'EntraGroupsBasicInfo' -WorksheetName 'GroupsBasicInfo' -Paths $Paths

        Write-Host "Export group data to files..."
        Export-InventoryData -Data $allGroupsCsv -BaseName 'EntraGroups' -Paths $Paths

        Write-Host "Export group members ($(@($allGroupMembers).Count) rows) to files..."
        Export-InventoryData -Data $allGroupMembers -BaseName 'GroupMembers' -Paths $Paths

        Write-Host "Export group welcome-email status ($(@($groupWelcomeMail).Count) groups) to files..."
        Export-InventoryData -Data $groupWelcomeMail -BaseName 'GroupWelcomeEmail' -Paths $Paths

        Write-Host "Done. Groups Information collected: $(@($allGroupsCsv).Count)" -ForegroundColor DarkGreen
        Write-Host "End $Section" -ForegroundColor Green

        return @{
            GroupBasicInfo    = $groupBasicInfo
            EntraGroups       = $allGroupsCsv
            GroupMembers      = $allGroupMembers
            GroupWelcomeEmail = $groupWelcomeMail
        }
    }
    catch {
        Write-Host "ERROR on $Section" -ForegroundColor Red
        Write-Host "ERROR:" (Get-AutodocErrorDetail $_)
    }
    finally { Write-AutodocGraphWarningSummary }
}
