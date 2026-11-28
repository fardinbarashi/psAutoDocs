# Autodoc v1.0
function Read-AutodocAnswer {
    <#
        Asks a question in the PowerShell window and repeats until the answer
        matches -Pattern. The question and the answer are also written as
        output lines, so the log in the Autodoc window and the transcript
        show them - the window points to the PowerShell window for the answer.
    #>
    param([Parameter(Mandatory)][string]$Prompt, [string]$Pattern = '^[YNJ]$')
    # in the window the run's log shows this line; on the console the prompt itself is enough
    if ($script:AutodocInGui) { Write-Host "QUESTION: $Prompt  -> answer in the PowerShell window" -ForegroundColor Yellow }
    $a = ''
    while ($a -notmatch $Pattern) { $a = "$(Read-Host $Prompt)".Trim().ToUpper() }
    Write-Host "  Answer: $a" -ForegroundColor DarkGray
    $a
}
