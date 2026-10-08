try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference" -and $ent.Name -like "*WD_M*") {
            Write-Host "Ladder Block: $($ent.Name) at $($ent.InsertionPoint[0]),$($ent.InsertionPoint[1])"
            if ($ent.HasAttributes) {
                foreach ($attr in $ent.GetAttributes()) {
                    if ($attr.TextString -ne "") {
                        Write-Host "  $($attr.TagString) = $($attr.TextString)"
                    }
                }
            }
        }
    }
} catch {
    Write-Error "Failed: $_"
}
