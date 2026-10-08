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
        Write-Error "AutoCAD MainWindowHandle is Zero."
        return
    }

    Write-Host "--- Automated Step-by-Step Wire Debugger ---"
    Write-Host "AutoCAD will be brought to the foreground."
    [WindowHelper]::SetForegroundWindow($hwnd) | Out-Null
    Start-Sleep -Milliseconds 1000
    
    # Send ESC keys to clear prompt
    [System.Windows.Forms.SendKeys]::SendWait("{ESC}{ESC}")
    Start-Sleep -Milliseconds 500
    
    $yCoords = @(18.0, 17.0, 16.0, 15.0)
    
    foreach ($y in $yCoords) {
        $yStr = $y.ToString([System.Globalization.CultureInfo]::InvariantCulture)
        
        Write-Host "`n[STEP 1] Drawing wire at y = $yStr via COM SendCommand..."
        $doc.SendCommand("AEWIRE 1.25,$yStr 11.25,$yStr `r")
        
        # Wait 2 full seconds so the user can see it drawn and see the loop active
        Write-Host "Waiting 2 seconds..."
        Start-Sleep -Seconds 2
        
        Write-Host "[STEP 2] Focusing AutoCAD and sending Enter key via SendKeys to exit loop..."
        [WindowHelper]::SetForegroundWindow($hwnd) | Out-Null
        Start-Sleep -Milliseconds 100
        [System.Windows.Forms.SendKeys]::SendWait("{ENTER}")
        
        # Wait 2 full seconds so the user can see it exit
        Write-Host "Waiting 2 seconds..."
        Start-Sleep -Seconds 2
        
        Write-Host "[STEP 3] Checking if AutoCAD is idle (CMDACTIVE = 0)..."
        $idle = $false
        for ($i = 0; $i -lt 20; $i++) {
            try {
                $val = $doc.GetVariable("CMDACTIVE")
                Write-Host "CMDACTIVE value is: $val"
                if ($val -eq 0) {
                    $idle = $true
                    break
                }
            } catch {
                Write-Host "COM call rejected. Retrying..."
            }
            Start-Sleep -Milliseconds 100
        }
        if (-not $idle) {
            Write-Warning "AutoCAD did not become idle."
        } else {
            Write-Host "AutoCAD is idle and ready."
        }
    }
    
    Write-Host "`nSuccess: Automated sequence completed."
} catch {
    Write-Error $_
}
