Add-Type -AssemblyName System.Windows.Forms

$signature = @"
using System;
using System.Runtime.InteropServices;

public static class WindowHelper {
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
}
"@

if (-not ([System.Management.Automation.PSTypeName]'WindowHelper').Type) {
    Add-Type -TypeDefinition $signature
}

try {
    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")
    $doc = $acad.ActiveDocument
    $proc = Get-Process acad -ErrorAction SilentlyContinue
    if (-not $proc) {
        Write-Error "AutoCAD process not found."
        return
    }
    $hwnd = $proc.MainWindowHandle
    if ($hwnd -eq [IntPtr]::Zero) {
        Write-Error "AutoCAD MainWindowHandle is Zero. Make sure AutoCAD window is open."
        return
    }

    Write-Host "--- Interactive Step-by-Step Wire Debugger ---"
    Write-Host "This script will pause at each step. Press ENTER in this terminal to proceed."
    Read-Host "Press ENTER to bring AutoCAD to foreground and start..."
    
    [WindowHelper]::SetForegroundWindow($hwnd) | Out-Null
    Start-Sleep -Milliseconds 500
    [System.Windows.Forms.SendKeys]::SendWait("{ESC}{ESC}")
    
    $yCoords = @(18.0, 17.0, 16.0, 15.0)
    
    foreach ($y in $yCoords) {
        $yStr = $y.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        
        Write-Host "`n[STEP] Drawing wire at y = $yStr via COM SendCommand..."
        $doc.SendCommand("AEWIRE 1.25,$yStr 11.25,$yStr `r")
        
        Read-Host "Wire drawn. Verify on screen. Press ENTER to send exit key..."
        
        Write-Host "Focusing AutoCAD and sending Enter key to exit the loop..."
        [WindowHelper]::SetForegroundWindow($hwnd) | Out-Null
        Start-Sleep -Milliseconds 100
        [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
        
        Read-Host "Exit key sent. Verify on screen that command prompt is idle. Press ENTER to continue to next wire..."
    }
    
    Write-Host "`nSuccess: Step-by-step sequence completed."
} catch {
    Write-Error $_
}
