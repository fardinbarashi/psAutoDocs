# Autodoc v1.0
function Get-AutodocPsEdition {
    <# 'Desktop' in Windows PowerShell 5.1, 'Core' in PowerShell 7. #>
    "$($PSVersionTable.PSEdition)"
}
