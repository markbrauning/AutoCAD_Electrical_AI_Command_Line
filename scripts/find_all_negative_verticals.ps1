try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "Vertical entities in X < 0 region:"
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        $t = $ent.ObjectName
        try {
            if ($t -eq "AcDbLine") {
                $x1 = $ent.StartPoint[0]
                $y1 = $ent.StartPoint[1]
                $x2 = $ent.EndPoint[0]
                $y2 = $ent.EndPoint[1]
                if ($x1 -lt 0 -and [Math]::Abs($x2 - $x1) -lt 0.1 -and [Math]::Abs($y2 - $y1) -gt 0.2) {
                    Write-Host "Line: from $x1,$y1 to $x2,$y2 on Layer: $($ent.Layer)"
                }
            } elseif ($t -eq "AcDbPolyline") {
                $min = New-Object Double[] 3
                $max = New-Object Double[] 3
                $ent.GetBoundingBox([ref]$min, [ref]$max)
                if ($min[0] -lt 0 -and ($max[0] - $min[0]) -lt 0.1 -and ($max[1] - $min[1]) -gt 0.2) {
                    Write-Host "Polyline: bounds $($min[0]),$($min[1]) to $($max[0]),$($max[1]) on Layer: $($ent.Layer)"
                }
            }
        } catch {
            # silently ignore per-entity error
        }
    }
} catch {
    Write-Error "Failed: $_"
}
