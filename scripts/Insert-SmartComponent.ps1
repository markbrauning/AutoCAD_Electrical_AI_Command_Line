param(
    [string]$BlockName,
    [double]$X,
    [double]$Y,
    [hashtable]$Attributes = @{},
    [bool]$ClearLoc = $true,
    [double]$ShiftRightX = 0.0,
    [array]$ShiftTags = @()
)

try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    # Use [char]34 (double quote) to construct the LISP command cleanly without escaping issues
    $dq = [char]34
    $lispCmd = "(setq old_os (getvar ${dq}OSMODE${dq})) (setvar ${dq}OSMODE${dq} 0) (c:wd_insym2 ${dq}$BlockName${dq} (list $X $Y 0.0) 1.0 nil) (setvar ${dq}OSMODE${dq} old_os)" + [char]13
    
    $doc.SendCommand($lispCmd)
    Write-Host "Success: Sent native insert command for $BlockName at $X,$Y"
    
    # Wait for async insertion and find block reference
    Start-Sleep -Milliseconds 450
    $blockRef = $null
    for ($i = $ms.Count - 1; $i -ge 0; $i--) {
        $ent = $ms.Item($i)
        if ($ent.ObjectName -eq "AcDbBlockReference" -and $ent.Name -like "$BlockName*") {
            $pt = $ent.InsertionPoint
            if ($pt -ne $null) {
                $dx = [Math]::Abs($pt[0] - $X)
                $dy = [Math]::Abs($pt[1] - $Y)
                if ($dx -lt 0.2 -and $dy -lt 0.2) {
                    $blockRef = $ent
                    break
                }
            }
        }
    }
    
    if ($blockRef -ne $null -and $blockRef.HasAttributes) {
        $attrs = $blockRef.GetAttributes()
        foreach ($attr in $attrs) {
            # Clear LOC and INST if requested to prevent unwanted visible tags like "NBS"
            if ($ClearLoc -and ($attr.TagString -eq "LOC" -or $attr.TagString -eq "INST")) {
                $attr.TextString = ""
            }
            
            # Apply custom attributes
            if ($Attributes.ContainsKey($attr.TagString)) {
                $attr.TextString = $Attributes[$attr.TagString]
            }
            
            # Perform programmatic attribute shifting to prevent overlaps
            if ($ShiftRightX -gt 0.0 -and $ShiftTags -contains $attr.TagString) {
                $ip = $attr.InsertionPoint
                if ($ip -ne $null) {
                    $newPt = New-Object Double[] 3
                    $newPt[0] = $ShiftRightX
                    $newPt[1] = $ip[1]
                    $newPt[2] = 0.0
                    $attr.InsertionPoint = $newPt
                }
            }
        }
        $blockRef.Update()
        Write-Host "Success: Configured attributes and layout for $BlockName at $X,$Y"
    }
} catch {
    Write-Error "Failed to insert component: $($_.Exception.Message)"
}
