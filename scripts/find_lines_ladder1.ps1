try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Lines in Ladder 1 region (X in [1.3, 11.2], Y in [1.1, 20.4]):"
    $count = 0
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbLine") {
            $x1 = $ent.StartPoint[0]
            $y1 = $ent.StartPoint[1]
            $x2 = $ent.EndPoint[0]
            $y2 = $ent.EndPoint[1]
            if ($x1 -gt 1.3 -and $x1 -lt 11.2 -and $x2 -gt 1.3 -and $x2 -lt 11.2) {
                Write-Host "Line: from $x1,$y1 to $x2,$y2 on Layer: $($ent.Layer)"
                $count++
            }
        }
    }
    Write-Host "Total lines found: $count"
} catch {
    Write-Error "Failed: $_"
}
