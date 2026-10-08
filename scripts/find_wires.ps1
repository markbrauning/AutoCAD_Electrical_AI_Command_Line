try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Vertical Lines on WIRES or other layers:"
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbLine") {
            $x1 = $ent.StartPoint[0]
            $y1 = $ent.StartPoint[1]
            $x2 = $ent.EndPoint[0]
            $y2 = $ent.EndPoint[1]
            $len = [Math]::Sqrt(($x2 - $x1)*($x2 - $x1) + ($y2 - $y1)*($y2 - $y1))
            # Check if vertical line (dx is small, dy is large)
            if ([Math]::Abs($x2 - $x1) -lt 0.01 -and $len -gt 5.0) {
                Write-Host "Vertical Line: from $x1,$y1 to $x2,$y2 on Layer: $($ent.Layer), Length: $len"
            }
        }
    }
} catch {
    Write-Error "Failed: $_"
}
