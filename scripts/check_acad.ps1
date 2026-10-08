
$signature = @"
using System;
using System.Runtime.InteropServices;

public static class ComHelper
{
    [DllImport("ole32.dll")]
    private static extern int CLSIDFromProgID([MarshalAs(UnmanagedType.LPWStr)] string lpszProgID, out Guid pclsid);

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void GetActiveObject(ref Guid rclsid, IntPtr pvReserved, [MarshalAs(UnmanagedType.IUnknown)] out object ppunk);

    public static object GetActiveObject(string progId)
    {
        try
        {
            Guid clsid;
            int hr = CLSIDFromProgID(progId, out clsid);
            if (hr < 0) return null;
            object obj;
            GetActiveObject(ref clsid, IntPtr.Zero, out obj);
            return obj;
        }
        catch {
            return null;
        }
    }
}
"@

Add-Type -TypeDefinition $signature

$acad = $null
foreach ($progId in @("AutoCAD.Application.25.1", "AutoCAD.Application")) {
    $acad = [ComHelper]::GetActiveObject($progId)
    if ($acad) {
        Write-Host "Connected via $progId"
        break
    }
}

if ($acad) {
    try {
        $doc = $acad.ActiveDocument
        Write-Host "Active Document: $($doc.Name)"
        Write-Host "Full Name: $($doc.FullName)"
    } catch {
        Write-Host "Error accessing ActiveDocument: $_"
    }
} else {
    Write-Host "AutoCAD instance not retrieved."
}

