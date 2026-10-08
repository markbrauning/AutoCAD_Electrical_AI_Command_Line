try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $extMin = $doc.GetVariable("EXTMIN")
    $extMax = $doc.GetVariable("EXTMAX")
    $limitsMin = $doc.GetVariable("LIMMIN")
    $limitsMax = $doc.GetVariable("LIMMAX")
    Write-Host "ExtMin: $($extMin[0]),$($extMin[1])"
    Write-Host "ExtMax: $($extMax[0]),$($extMax[1])"
    Write-Host "LimitsMin: $($limitsMin[0]),$($limitsMin[1])"
    Write-Host "LimitsMax: $($limitsMax[0]),$($limitsMax[1])"
} catch {
    Write-Error "Failed: $_"
}
