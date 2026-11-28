# Autodoc v1.0
function Get-AllGroupOwners {
    <# Returns the owners of a group as simple objects (id / name / UPN / mail). #>
    param([string]$GroupId)

    $owners = try { Get-MgGroupOwner -GroupId $GroupId -All -ErrorAction Stop } catch { Write-AutodocGraphWarning -Kind 'group owners' -Target $GroupId -ErrorRecord $_ }
    $owners | ForEach-Object {
        [pscustomobject]@{
            Id                = $_.Id
            DisplayName       = $_.AdditionalProperties.displayName
            UserPrincipalName = $_.AdditionalProperties.userPrincipalName
            Mail              = $_.AdditionalProperties.mail
        }
    }
}
