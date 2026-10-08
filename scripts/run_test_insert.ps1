try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Testing HLS12 insertion..."
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $insertScript = Join-Path $scriptDir "Insert-SmartComponent.ps1"
    
    & $insertScript -BlockName "HLS12" -X 6.5 -Y 14.0 -Attributes @{ TAG1 = "LS2"; DESC1 = "TEST" }
    Write-Host "Insertion completed!"
} catch {
    Write-Error "Failed: $_"
}
