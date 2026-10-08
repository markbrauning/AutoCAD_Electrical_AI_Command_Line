try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference" -and $ent.Name -like "*BORDER*") {
            Write-Host "Border block name: $($ent.Name) at $($ent.InsertionPoint[0]),$($ent.InsertionPoint[1])"
        }
    }
} catch {
    Write-Error "Failed: $_"
}
