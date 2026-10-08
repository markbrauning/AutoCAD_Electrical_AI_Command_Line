try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    Write-Host "Total ModelSpace entities: $($ms.Count)"
    
    # Group entities by type
    $types = @{}
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        $t = $ent.ObjectName
        $types[$t] = $types[$t] + 1
    }
    
    foreach ($k in $types.Keys) {
        Write-Host "Type: $k - Count: $($types[$k])"
    }

    # Print the last 15 entities to see what was recently added or what is there
    Write-Host "Recent entities:"
    $start = [Math]::Max(0, $ms.Count - 15)
    for ($i = $start; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference") {
            Write-Host "Block: $($ent.Name) at $($ent.InsertionPoint[0]),$($ent.InsertionPoint[1])"
        } elseif ($ent.ObjectName -eq "AcDbLine") {
            Write-Host "Line: from $($ent.StartPoint[0]),$($ent.StartPoint[1]) to $($ent.EndPoint[0]),$($ent.EndPoint[1]) on Layer: $($ent.Layer)"
        } elseif ($ent.ObjectName -eq "AcDbText" -or $ent.ObjectName -eq "AcDbMText") {
            Write-Host "Text: `"$($ent.TextString)`" at $($ent.InsertionPoint[0]),$($ent.InsertionPoint[1])"
        } else {
            Write-Host "Entity: $($ent.ObjectName)"
        }
    }
} catch {
    Write-Error "Failed: $($_.Exception.Message)"
}
