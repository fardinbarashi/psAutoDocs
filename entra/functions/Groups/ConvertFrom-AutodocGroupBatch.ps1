# Autodoc v1.0
<#
    The group details read with Invoke-AutodocGraphBatch (one batch request for
    many groups) turned into exactly what the per-group functions return:
    Get-AllGroupOwners, Get-GroupMemberOfInfo, Get-GroupRoleAssignments,
    Get-GroupApplications, Get-GroupMembersWithDetails and
    Get-GroupWelcomeEmailEnabled. A failed answer is reported once per kind
    (Write-AutodocGraphWarning) and gives the same empty value as before.
#>

function ConvertFrom-AutodocGroupOwners {
    param($Result, [string]$GroupId)
    if ($null -eq $Result -or $Result.Error) { Write-AutodocGraphWarning -Kind 'group owners' -Target $GroupId -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' }); return }
    foreach ($o in @($Result.Value)) {
        [pscustomobject]@{
            Id                = Get-AutodocItemValue $o 'id'
            DisplayName       = Get-AutodocItemValue $o 'displayName'
            UserPrincipalName = Get-AutodocItemValue $o 'userPrincipalName'
            Mail              = Get-AutodocItemValue $o 'mail'
        }
    }
}

function ConvertFrom-AutodocGroupMemberOf {
    param($Result, [string]$GroupId)
    $groupMemberships = @(); $administrativeUnits = @(); $directoryRoles = @()
    if ($null -eq $Result -or $Result.Error) { Write-AutodocGraphWarning -Kind 'group memberships (memberOf)' -Target $GroupId -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' }) }
    else {
        foreach ($item in @($Result.Value)) {
            $odataType   = Get-AutodocItemValue $item '@odata.type'
            $displayName = Get-AutodocItemValue $item 'displayName'
            if     ($odataType -eq '#microsoft.graph.group')              { $groupMemberships    += $displayName }
            elseif ($odataType -eq '#microsoft.graph.administrativeUnit') { $administrativeUnits += $displayName }
            elseif ($odataType -eq '#microsoft.graph.directoryRole')      { $directoryRoles      += $displayName }
        }
    }
    @{
        GroupMemberships    = ($groupMemberships    | Sort-Object -Unique) -join "; "
        AdministrativeUnits = ($administrativeUnits | Sort-Object -Unique) -join "; "
        MemberOfRoles       = ($directoryRoles      | Sort-Object -Unique) -join "; "
    }
}

function ConvertFrom-AutodocGroupRoles {
    <# -RoleNameLookup: role definition id -> display name (read once for all groups). #>
    param($Result, [string]$GroupId, [hashtable]$RoleNameLookup)
    if ($null -eq $Result -or $Result.Error) { Write-AutodocGraphWarning -Kind 'group role assignments' -Target $GroupId -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' }); return "" }
    $assignments = @($Result.Value)
    if (-not $assignments.Count) { return "" }
    $roleNames = foreach ($a in $assignments) {
        $defId = "$(Get-AutodocItemValue $a 'roleDefinitionId')"
        if ($RoleNameLookup -and $RoleNameLookup.ContainsKey($defId) -and $RoleNameLookup[$defId]) { $RoleNameLookup[$defId] } else { $defId }
    }
    return ($roleNames | Sort-Object -Unique) -join "; "
}

function ConvertFrom-AutodocGroupApps {
    param($Result, [string]$GroupId)
    if ($null -eq $Result -or $Result.Error) { Write-AutodocGraphWarning -Kind 'group app role assignments' -Target $GroupId -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' }); return "" }
    $apps = @($Result.Value)
    if (-not $apps.Count) { return "" }
    $appNames = foreach ($app in $apps) {
        $name = Get-AutodocItemValue $app 'resourceDisplayName'; $rid = Get-AutodocItemValue $app 'resourceId'
        if ($name) { $name } elseif ($rid) { [string]$rid }
    }
    return ($appNames | Sort-Object -Unique) -join "; "
}

function Get-AutodocGroupMemberUserIds {
    <# The user members of a group from its batch answer (other member types are skipped, as before). #>
    param($Result)
    if ($null -eq $Result -or $Result.Error) { return @() }
    @(foreach ($m in @($Result.Value)) { if ((Get-AutodocItemValue $m '@odata.type') -eq '#microsoft.graph.user') { "$(Get-AutodocItemValue $m 'id')" } })
}

function ConvertFrom-AutodocGroupMembers {
    <# Member rows enriched from -UserDetailsLookup (users of the user section plus those read for the groups). #>
    param($Result, [string]$GroupId, [string]$GroupDisplayName, [hashtable]$UserDetailsLookup)
    if ($null -eq $Result -or $Result.Error) {
        Write-AutodocGraphWarning -Kind 'group members' -Target $GroupDisplayName -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' })
        return @()
    }
    $rows = [System.Collections.Generic.List[object]]::new()
    foreach ($userId in (Get-AutodocGroupMemberUserIds -Result $Result)) {
        if (-not $UserDetailsLookup.ContainsKey($userId)) { continue }   # could not be read (counted as a warning)
        $d = $UserDetailsLookup[$userId]
        $rows.Add([pscustomobject]@{
            GroupId            = $GroupId
            GroupDisplayName   = $GroupDisplayName
            UserId             = $d.Id
            DisplayName        = $d.DisplayName
            UserPrincipalName  = $d.UserPrincipalName
            Department         = $d.Department
            OfficeLocation     = $d.OfficeLocation
            Manager            = $d.Manager
            ManagerDisplayName = $d.ManagerDisplayName
        })
    }
    $rows.ToArray()   # unrolled; the caller wraps it in @()
}

function ConvertFrom-AutodocUserDetail {
    <# A user read with /users/{id}?$select=...&$expand=manager as the lookup entry Get-GroupMembersWithDetails built. #>
    param($Body)
    $mgr = Get-AutodocItemValue $Body 'manager'
    [pscustomobject]@{
        Id                 = Get-AutodocItemValue $Body 'id'
        DisplayName        = Get-AutodocItemValue $Body 'displayName'
        UserPrincipalName  = Get-AutodocItemValue $Body 'userPrincipalName'
        Department         = Get-AutodocItemValue $Body 'department'
        OfficeLocation     = Get-AutodocItemValue $Body 'officeLocation'
        Manager            = $(if ($mgr) { Get-AutodocItemValue $mgr 'userPrincipalName' })
        ManagerDisplayName = $(if ($mgr) { Get-AutodocItemValue $mgr 'displayName' })
    }
}

function ConvertFrom-AutodocGroupWelcome {
    <# $true/$false from the beta group (autoSubscribeNewMembers), $null for other groups or when it could not be read. #>
    param($Result, [string]$GroupId, [AllowNull()][AllowEmptyCollection()][string[]]$GroupTypes = @())
    if (-not $GroupTypes -or $GroupTypes -notcontains 'Unified') { return $null }
    if ($null -eq $Result -or $Result.Error) { Write-AutodocGraphWarning -Kind 'group welcome e-mail setting' -Target $GroupId -ErrorRecord $(if ($Result) { "$($Result.Error)" } else { 'No answer from Microsoft Graph.' }); return $null }
    $v = Get-AutodocItemValue $Result.Body 'autoSubscribeNewMembers'
    if ($null -ne $v) { return [bool]$v }
    return $null
}
