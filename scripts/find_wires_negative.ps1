try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Lines in X < 0 region:"
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbLine") {
            $x1 = $ent.StartPoint[0]
            $y1 = $ent.StartPoint[1]
            $x2 = $ent.EndPoint[0]
            $y2 = $ent.EndPoint[1]
            if ($x1 -lt 0 -or $x2 -lt 0) {
                Write-Host "Line: from $x1,$y1 to $x2,$y2 on Layer: $($ent.Layer)"
            }
        }
    }
} catch {
    Write-Error "Failed: $_"
}
