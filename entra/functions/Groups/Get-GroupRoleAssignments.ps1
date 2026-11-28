# Autodoc v1.0
function Get-GroupRoleAssignments {
    <# Directory role assignments where the group is the principal, resolved to role names. #>
    param([string]$GroupId)

    $assignments = try { Get-MgRoleManagementDirectoryRoleAssignment -All -Filter "principalId eq '$GroupId'" -ErrorAction Stop } catch { Write-AutodocGraphWarning -Kind 'group role assignments' -Target $GroupId -ErrorRecord $_ }
    if (-not $assignments) { return "" }

    $roleNames = foreach ($assignment in $assignments) {
        try {
            $roleDef = Get-MgRoleManagementDirectoryRoleDefinition -UnifiedRoleDefinitionId $assignment.RoleDefinitionId -ErrorAction Stop
            if ($roleDef.DisplayName) { $roleDef.DisplayName } else { $assignment.RoleDefinitionId }
        }
        catch { $assignment.RoleDefinitionId }
    }
    return ($roleNames | Sort-Object -Unique) -join "; "
}
