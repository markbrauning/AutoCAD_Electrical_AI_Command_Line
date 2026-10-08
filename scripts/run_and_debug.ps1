try {
    $error.Clear()
    & 'C:\Users\mbrauning\Documents\Repos\ACS_ACE_AI_Command_Line\scripts\Draw-HandSchematic.ps1'
} catch {
    Write-Host "Caught error in run_and_debug:"
    Write-Host $_.Exception.Message
    Write-Host $_.ScriptStackTrace
}
