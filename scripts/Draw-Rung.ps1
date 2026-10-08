param(
    [double]$Y,
    [System.Collections.ArrayList]$Components
)

try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $ms = $doc.ModelSpace
    
    # 1. Set layer to WIRES
    try {
        $doc.ActiveLayer = $doc.Layers.Item("WIRES")
    } catch {}
    
    # 2. Draw wire using AutoCAD Electrical c:wd_wire API (triggers dots/jumps automatically)
    $yStr = $Y.ToString([System.Globalization.CultureInfo]::InvariantCulture)
    $lispCmd = "(c:wd_wire (list 1.25 $yStr 0.0) (list 11.25 $yStr 0.0) `"WIRES`")" + [char]13
    $doc.SendCommand($lispCmd)
    Start-Sleep -Milliseconds 150
    Write-Host "Success: Drew wire rung at Y=$Y using c:wd_wire"
    
    # Note: Step 3 (inserting manual WDDOT dots) is removed because c:wd_wire automatically 
    # places junction dots when connecting to existing vertical rails/wires.
    
    # 4. Determine script directory to run Insert-SmartComponent.ps1 relatively
    $scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path
    $insertScript = Join-Path $scriptDir "Insert-SmartComponent.ps1"
    
    # 5. Insert components using the native insert logic (which auto-splits wires)
    foreach ($comp in $Components) {
        $name = $comp.BlockName
        $x = $comp.X
        
        $params = @{
            BlockName = $name
            X = $x
            Y = $Y
        }
        
        if ($comp.Attributes) { $params["Attributes"] = $comp.Attributes }
        if ($comp.ClearLoc -ne $null) { $params["ClearLoc"] = $comp.ClearLoc }
        if ($comp.ShiftRightX) { $params["ShiftRightX"] = $comp.ShiftRightX }
        if ($comp.ShiftTags) { $params["ShiftTags"] = $comp.ShiftTags }
        
        & $insertScript @params
        Start-Sleep -Milliseconds 500
    }
    
    # Force redraw
    try {
        $doc.Regen(1)
    } catch {}
    
    Write-Host "Rung Y=$Y completed successfully."
} catch {
    Write-Error "Failed: $($_.Exception.Message)"
}

