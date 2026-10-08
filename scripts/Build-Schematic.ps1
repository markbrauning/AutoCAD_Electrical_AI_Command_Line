param(
    [string]$JsonPath
)

try {
    # Resolve path
    $resolvedPath = (Resolve-Path $JsonPath).ProviderPath
    if (-not (Test-Path $resolvedPath)) {
        Write-Error "JSON file not found at: $JsonPath"
        return
    }
    
    # Read and parse JSON
    $json = Get-Content -Raw -Path $resolvedPath | ConvertFrom-Json
    
    # Connect to AutoCAD
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace

    # Add O:\Libs\jic125 to support search path so AutoCAD can find component blocks
    Write-Host "Configuring AutoCAD block library path (O:\Libs\jic125)..."
    $supportPathLisp = '(progn (vl-load-com) (setq paths (vla-get-SupportPath (vla-get-Files (vla-get-Preferences (vlax-get-acad-object))))) (if (not (vl-string-search "O:\\Libs\\jic125" paths)) (vla-put-SupportPath (vla-get-Files (vla-get-Preferences (vlax-get-acad-object))) (strcat paths ";O:\\Libs\\jic125"))))' + [char]13
    $doc.SendCommand($supportPathLisp)
    Start-Sleep -Milliseconds 250
    
    # Set layer to WIRES
    try {
        $doc.ActiveLayer = $doc.Layers.Item("WIRES")
    } catch {}

    # 1. Cleanup region if defined
    if ($json.CleanupRegion) {
        Write-Host "Performing cleanup..."
        $xMin = $json.CleanupRegion.xMin
        $xMax = $json.CleanupRegion.xMax
        $yMin = $json.CleanupRegion.yMin
        $yMax = $json.CleanupRegion.yMax
        
        $deletedCount = 0
        for ($i = $ms.Count - 1; $i -ge 0; $i--) {
            $ent = $ms.Item($i)
            $isMatch = $false
            if ($ent.ObjectName -eq "AcDbBlockReference") {
                if ($ent.Name -like "*WD_M*" -or $ent.Name -like "*BORDER*") {
                    # Skip border/configuration block
                } else {
                    $pt = $ent.InsertionPoint
                    if ($pt -ne $null) {
                        $x = $pt[0]; $y = $pt[1]
                        if ($x -ge $xMin -and $x -le $xMax -and $y -ge $yMin -and $y -le $yMax) {
                            $isMatch = $true
                        }
                    }
                }
            } elseif ($ent.ObjectName -eq "AcDbLine") {
                $ptStart = $ent.StartPoint; $ptEnd = $ent.EndPoint
                if ($ptStart -ne $null -and $ptEnd -ne $null) {
                    $x = ($ptStart[0] + $ptEnd[0]) / 2
                    $y = ($ptStart[1] + $ptEnd[1]) / 2
                    if ($x -ge $xMin -and $x -le $xMax -and $y -ge $yMin -and $y -le $yMax) {
                        $isMatch = $true
                    }
                }
            } elseif ($ent.ObjectName -eq "AcDbText" -or $ent.ObjectName -eq "AcDbMText") {
                $pt = $ent.InsertionPoint
                if ($pt -ne $null) {
                    $x = $pt[0]; $y = $pt[1]
                    if ($x -ge $xMin -and $x -le $xMax -and $y -ge $yMin -and $y -le $yMax) {
                        $isMatch = $true
                    }
                }
            }
            if ($isMatch) {
                $ent.Delete()
                $deletedCount++
            }
        }
        Write-Host "Deleted $deletedCount existing entities."
    }
    
    # Helper to draw wire using AutoCAD Electrical c:wd_wire LISP API (triggers dots/jumps automatically)
    $drawWire = {
        param([double]$x1, [double]$y1, [double]$x2, [double]$y2)
        
        $x1Str = $x1.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        $y1Str = $y1.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        $x2Str = $x2.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        $y2Str = $y2.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        
        # Call the AutoCAD Electrical LISP wire routine on the WIRES layer
        $lispCmd = "(c:wd_wire (list $x1Str $y1Str 0.0) (list $x2Str $y2Str 0.0) `"WIRES`")" + [char]13
        $doc.SendCommand($lispCmd)
        
        # Small delay to allow AutoCAD Electrical to evaluate junctions/crossings
        Start-Sleep -Milliseconds 150
    }
    
    # 2. Draw wires
    if ($json.Wires) {
        Write-Host "Drawing wires..."
        foreach ($w in $json.Wires) {
            & $drawWire $w.x1 $w.y1 $w.x2 $w.y2
        }
    }
    
    # 4. Insert components
    if ($json.Components) {
        Write-Host "Inserting schematic components..."
        $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
        $insertScript = Join-Path $scriptDir "Insert-SmartComponent.ps1"
        
        foreach ($comp in $json.Components) {
            $params = @{
                BlockName = $comp.blockName
                X = $comp.x
                Y = $comp.y
                ClearLoc = $true
            }
            if ($comp.attributes) {
                $attrs = @{}
                foreach ($prop in $comp.attributes.PSObject.Properties) {
                    $attrs[$prop.Name] = $prop.Value
                }
                $params["Attributes"] = $attrs
            }
            if ($comp.isCoil) {
                $params["ShiftRightX"] = 11.5
                $params["ShiftTags"] = @("DESC1", "DESC2", "DESC3", "NC", "NO", "XREFNC", "XREFNO")
            }
            & $insertScript @params
            Start-Sleep -Milliseconds 600
        }
    }
    
    # 5. Place wire labels
    if ($json.WireLabels) {
        Write-Host "Placing wire labels..."
        foreach ($wl in $json.WireLabels) {
            $p = New-Object Double[] 3
            $p[0] = $wl.x; $p[1] = $wl.y; $p[2] = 0.0
            
            # Call c:wd_putwnxy API to insert and link standard wire number
            $dq = [char]34
            $label = $wl.label
            $lispCmd = "(c:wd_putwnxy (list $($wl.x) $($wl.y) 0.0) ${dq}$label${dq})" + [char]13
            $doc.SendCommand($lispCmd)
            Start-Sleep -Milliseconds 250
        }
    }
    
    # 6. Add annotation text
    if ($json.Text) {
        Write-Host "Placing text labels..."
        foreach ($txt in $json.Text) {
            $p = New-Object Double[] 3
            $p[0] = $txt.x; $p[1] = $txt.y; $p[2] = 0.0
            $height = 0.10
            if ($txt.height) { $height = $txt.height }
            
            $txtObj = $ms.AddText($txt.text, $p, $height)
            try {
                $txtObj.Layer = "TEXT"
            } catch {}
            if ($txt.align -eq "Center") {
                $txtObj.Alignment = 4 # acAlignmentCenter
                $txtObj.TextAlignmentPoint = $p
            }
        }
    }
    
    # Regen
    $doc.Regen(1)
    Write-Host "Schematic drew successfully from JSON config."
} catch {
    Write-Error "Failed: $($_.Exception.Message)"
}

