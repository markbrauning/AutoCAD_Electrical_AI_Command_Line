try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    $testBlocks = @("HA1D1", "HA1D2", "HA1S1", "HA1S3", "HA1S4", "HA1X1", "HBA1R", "HCB1", "HCN1RDUP", "HDV11_3.0", "HEN11_EG", "HFU1", "HLT1AP", "HLT1GP", "HPB11", "HS0_11", "HS0_21", "HSS113", "HSS21", "HT1002_C_W")
    
    foreach ($blockName in $testBlocks) {
        $p = New-Object Double[] 3
        $p[0] = 50.0 # way out of the way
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
