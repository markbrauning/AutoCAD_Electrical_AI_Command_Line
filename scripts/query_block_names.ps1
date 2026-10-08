try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $blocks = $doc.Blocks
    Write-Host "Total Block definitions: $($blocks.Count)"
    
    $blockNames = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $blocks.Count; $i++) {
        $b = $blocks.Item($i)
        if (-not $b.IsLayout -and -not $b.IsXRef) {
            $null = $blockNames.Add($b.Name)
        }
    }
    $blockNames.Sort()
    Write-Host "User Block Definitions:"
    foreach ($name in $blockNames) {
        Write-Host "  $name"
    }
} catch {
    Write-Error "Failed: $($_.Exception.Message)"
}
