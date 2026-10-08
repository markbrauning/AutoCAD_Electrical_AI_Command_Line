
$signature = @"
using System;
using System.Runtime.InteropServices;

public static class WindowHelper {
    [DllImport("user32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    public static extern bool SetForegroundWindow(IntPtr hWnd);

    [DllImport("user32.dll")]
    public static extern void keybd_event(byte bVk, byte bScan, uint dwFlags, int dwExtraInfo);
}
"@

if (-not ([System.Management.Automation.PSTypeName]'WindowHelper').Type) {
    Add-Type -TypeDefinition $signature
}

try {
    $proc = Get-Process acad -ErrorAction SilentlyContinue
    if ($proc) {
        $hwnd = $proc.MainWindowHandle
        if ($hwnd -ne [IntPtr]::Zero) {
            [WindowHelper]::SetForegroundWindow($hwnd)
            Start-Sleep -Milliseconds 200
            
            # Send ESC key 5 times
            for ($i = 0; $i -lt 5; $i++) {
                [WindowHelper]::keybd_event(0x1B, 0, 0, 0)
                [WindowHelper]::keybd_event(0x1B, 0, 2, 0)
                Start-Sleep -Milliseconds 100
            }
            Write-Host "Sent multiple ESC keys to AutoCAD main window."
        } else {
            Write-Host "AutoCAD MainWindowHandle is Zero."
        }
    } else {
        Write-Host "AutoCAD process not found."
    }
} catch {
    Write-Host "Error sending ESC: $_"
}

