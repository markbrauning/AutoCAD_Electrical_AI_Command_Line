try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    Write-Host "ModelSpace Blocks:"
    for ($i = 0; $i -lt $ms.Count; $i++) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference") {
            $name = $ent.Name
            $ip = $ent.InsertionPoint
            $attrs = @()
            if ($ent.HasAttributes) {
                foreach ($attr in $ent.GetAttributes()) {
                    if ($attr.TextString -ne "") {
                        $attrs += "$($attr.TagString)=$($attr.TextString)"
                    }
                }
            }
            Write-Host "Block $name at $($ip[0]),$($ip[1]) - Attributes: $($attrs -join '; ')"
        }
    }
} catch {
    Write-Error "Failed: $_"
}
