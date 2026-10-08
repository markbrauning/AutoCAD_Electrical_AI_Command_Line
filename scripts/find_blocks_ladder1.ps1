try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Blocks in Ladder 1 region (X in [0.5, 15], Y in [0.5, 22]):"
    $count = 0
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference") {
            $ip = $ent.InsertionPoint
            if ($ip[0] -gt 0.5 -and $ip[0] -lt 15.0 -and $ip[1] -gt 0.5 -and $ip[1] -lt 22.0) {
                Write-Host "Block: $($ent.Name) at $($ip[0]),$($ip[1])"
                $count++
            }
        }
    }
    Write-Host "Total blocks found in Ladder 1: $count"
} catch {
    Write-Error "Failed: $_"
}
