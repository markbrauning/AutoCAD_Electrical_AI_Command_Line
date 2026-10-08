try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    $testBlocks = @("HW01_1", "HW02_1", "HW02_1B", "HZM11_DW_OL_37.5x21.5", "HZM11_DW_RP_PH", "WD_M", "WD_WCH", "WD_WNH", "WD_WNV", "WDDOT")
    
    foreach ($blockName in $testBlocks) {
        $p = New-Object Double[] 3
        $p[0] = 50.0
        $p[1] = 50.0
        $p[2] = 0.0
        try {
            $blockRef = $ms.InsertBlock($p, $blockName, 1.0, 1.0, 1.0, 0.0)
            if ($blockRef.HasAttributes) {
                $attrs = $blockRef.GetAttributes()
                $tags = @()
                foreach ($attr in $attrs) {
                    $tags += "$($attr.TagString)=$($attr.TextString)"
                }
                Write-Host "Block $blockName tags: $($tags -join ', ')"
            } else {
                Write-Host "Block $blockName has no attributes"
            }
            $blockRef.Delete()
        } catch {
            $msg = $_.Exception.Message
            Write-Host "Failed for $blockName : $msg"
        }
    }
} catch {
    Write-Error "Failed: $_"
}
