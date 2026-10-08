try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    $testBlocks = @("HPB12", "HLS11", "HLS12", "HPS11", "HPS12", "HLS11C", "HLS12C")
    
    # We will use c:wd_insym2 via SendCommand to insert
    foreach ($blockName in $testBlocks) {
        $dq = [char]34
        $lispCmd = "(setq old_os (getvar ${dq}OSMODE${dq})) (setvar ${dq}OSMODE${dq} 0) (c:wd_insym2 ${dq}$blockName${dq} (list 50.0 50.0 0.0) 1.0 nil) (setvar ${dq}OSMODE${dq} old_os)" + [char]13
        $doc.SendCommand($lispCmd)
        Start-Sleep -Milliseconds 600
        
        # Check if it was inserted
        $found = $false
        for ($i = $ms.Count - 1; $i -ge 0; $i--) {
            $ent = $ms.Item($i)
            if ($ent.ObjectName -eq "AcDbBlockReference" -and $ent.Name -like "$blockName*") {
                $found = $true
                $ent.Delete()
                break
            }
        }
        Write-Host "Block $blockName availability: $found"
    }
} catch {
    Write-Error "Failed: $_"
}
