<#
.SYNOPSIS
    Executes commands, LISP code, or custom scripts in the active AutoCAD application instance across isolated Windows desktops.
.DESCRIPTION
    Compiles a C# launcher that calls CreateProcess with the lpDesktop parameter set to "WinSta0\Default" to bypass desktop isolation.
    Can execute standard AutoCAD commands, load LISP files, evaluate LISP expressions, or execute a custom PowerShell script containing AutoCAD COM calls.
.PARAMETER Command
    Standard AutoCAD command to send to the active drawing (e.g. "_.qsave" or "_.regen").
.PARAMETER LispFile
    Path to a LISP file (.lsp) to load into AutoCAD.
.PARAMETER LispExpression
    AutoLISP expression to evaluate (e.g. "(c:my_custom_lisp_command)").
.PARAMETER ScriptFile
    Path to a custom PowerShell script containing AutoCAD COM operations to run in the default desktop session.
.PARAMETER ReturnVariable
    Name of the AutoCAD System Variable to read and return after executing the action (e.g., "USERS1").
.EXAMPLE
    .\Invoke-AutoCADCommand.ps1 -Command "_.zoom`rextents`r"
.EXAMPLE
    .\Invoke-AutoCADCommand.ps1 -LispExpression "(setvar `"USERS1`" (getvar `"CLAYER`"))" -ReturnVariable "USERS1"
#>
param(
    [string]$Command,
    [string]$LispFile,
    [string]$LispExpression,
    [string]$ScriptFile,
    [string]$ReturnVariable
)

# Compile launcher code
$code = @"
using System;
using System.Runtime.InteropServices;

public class DesktopLauncher {
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    public struct STARTUPINFO {
        public int cb;
        public string lpReserved;
        public string lpDesktop;
        public string lpTitle;
        public int dwX;
        public int dwY;
        public int dwXSize;
        public int dwYSize;
        public int dwXCountChars;
        public int dwYCountChars;
        public int dwFillAttribute;
        public int dwFlags;
        public short wShowWindow;
        public short cbReserved2;
        public IntPtr lpReserved2;
        public IntPtr hStdInput;
        public IntPtr hStdOutput;
        public IntPtr hStdError;
    }

    [StructLayout(LayoutKind.Sequential)]
    public struct PROCESS_INFORMATION {
        public IntPtr hProcess;
        public IntPtr hThread;
        public int dwProcessId;
        public int dwThreadId;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    public static extern bool CreateProcess(
        string lpApplicationName,
        string lpCommandLine,
        IntPtr lpProcessAttributes,
        IntPtr lpThreadAttributes,
        bool bInheritHandles,
        uint dwCreationFlags,
        IntPtr lpEnvironment,
        string lpCurrentDirectory,
        ref STARTUPINFO lpStartupInfo,
        out PROCESS_INFORMATION lpProcessInformation);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern uint WaitForSingleObject(IntPtr hHandle, uint dwMilliseconds);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool GetExitCodeProcess(IntPtr hProcess, out uint lpExitCode);

    [DllImport("kernel32.dll", SetLastError = true)]
    public static extern bool CloseHandle(IntPtr hObject);

    public static string RunInDefaultDesktop(string commandLine, string workingDir) {
        STARTUPINFO si = new STARTUPINFO();
        si.cb = Marshal.SizeOf(si);
        si.lpDesktop = "WinSta0\\Default";

        PROCESS_INFORMATION pi = new PROCESS_INFORMATION();
        bool success = CreateProcess(
            null,
            commandLine,
            IntPtr.Zero,
            IntPtr.Zero,
            false,
            0,
            IntPtr.Zero,
            workingDir,
            ref si,
            out pi);

        if (!success) {
            return "CreateProcess failed: " + Marshal.GetLastWin32Error();
        }

        WaitForSingleObject(pi.hProcess, 30000); // 120 seconds max wait
        uint exitCode;
        GetExitCodeProcess(pi.hProcess, out exitCode);

        CloseHandle(pi.hProcess);
        CloseHandle(pi.hThread);

        return "ExitCode: 0x" + exitCode.ToString("X");
    }
}
"@

# Check if DesktopLauncher is already compiled
if (-not ([System.Management.Automation.PSTypeName]'DesktopLauncher').Type) {
    Add-Type -TypeDefinition $code
}

# Determine script path to run
$runScriptPath = $null
$isTempScript = $false

if ($ScriptFile) {
    if (-not (Test-Path $ScriptFile)) {
        Write-Error "Specified script file not found: $ScriptFile"
        return
    }
    $runScriptPath = (Resolve-Path $ScriptFile).ProviderPath
} else {
    # Generate a temporary COM automation script
    $tempPath = [System.IO.Path]::GetTempFileName() + ".ps1"
    $isTempScript = $true
    
    $sb = New-Object System.Text.StringBuilder
    $null = $sb.AppendLine('try {')
    $null = $sb.AppendLine('    $acad = [System.Runtime.InteropServices.Marshal]::GetActiveObject("AutoCAD.Application")')
    $null = $sb.AppendLine('    $doc = $acad.ActiveDocument')
    
    if ($ReturnVariable) {
        # Clear variable before running command
        $null = $sb.AppendLine("    try { `$doc.SetVariable(`"$ReturnVariable`", `"`") } catch {}")
    }
    
    if ($Command) {
        # Carriage return at the end
        $cmdStr = $Command
        if (-not $cmdStr.EndsWith("`r") -and -not $cmdStr.EndsWith([char]13)) {
            $cmdStr += "`r"
        }
        $escapedCmd = $cmdStr.Replace('"', '`"')
        $null = $sb.AppendLine("    `$doc.SendCommand(`"$escapedCmd`")")
    }
    
    if ($LispFile) {
        $fullLspPath = [System.IO.Path]::GetFullPath($LispFile).Replace('\', '\\')
        $null = $sb.AppendLine('    $doc.SendCommand("(load `"' + $fullLspPath + '`")" + [char]13)')
    }
    
    if ($LispExpression) {
        $exprStr = $LispExpression
        if (-not $exprStr.EndsWith("`r") -and -not $exprStr.EndsWith([char]13)) {
            $exprStr += "`r"
        }
        $escapedExpr = $exprStr.Replace('"', '`"')
        $null = $sb.AppendLine("    `$doc.SendCommand(`"$escapedExpr`")")
    }
    
    if ($ReturnVariable) {
        # Poll for the variable to be updated (up to 2 seconds) to account for asynchronous SendCommand execution
        $null = $sb.AppendLine("    `$val = `"`"")
        $null = $sb.AppendLine("    for (`$i = 0; `$i -lt 20; `$i++) {")
        $null = $sb.AppendLine("        try { `$val = `$doc.GetVariable(`"$ReturnVariable`") } catch {}")
        $null = $sb.AppendLine("        if (`$val) { break }")
        $null = $sb.AppendLine("        Start-Sleep -Milliseconds 100")
        $null = $sb.AppendLine("    }")
        $null = $sb.AppendLine("    Write-Output `"[RESULT]`$val`"")
    }
    
    $null = $sb.AppendLine('    Write-Host "Success"')
    $null = $sb.AppendLine('} catch {')
    $null = $sb.AppendLine('    Write-Error "Failed: $($_.Exception.Message)"')
    $null = $sb.AppendLine('}')
    
    Set-Content -Path $tempPath -Value $sb.ToString() -Encoding UTF8
    Copy-Item -Path $tempPath -Destination "C:\Users\mbrauning\.gemini\antigravity\brain\5e633c60-8abf-4313-8423-20dde078c829\scratch\generated_temp_script.ps1" -Force
    $runScriptPath = $tempPath
}

try {
    # Define cmdline to run in default desktop
    $runScriptPathEscaped = $runScriptPath -replace '\\', '/'
    $tempOutFile = [System.IO.Path]::GetTempFileName() -replace '\\', '/'
    
    # Use *> to redirect all streams (including Write-Host and Write-Error) to the temp file
    $cmdLineWithRedirection = "powershell.exe -NoProfile -ExecutionPolicy Bypass -Command `"& `"$runScriptPathEscaped`" *> `"$tempOutFile`"`""
    
    $result = [DesktopLauncher]::RunInDefaultDesktop($cmdLineWithRedirection, "C:\\")
    
    if (Test-Path $tempOutFile) {
        $outContent = Get-Content -Path $tempOutFile
        Remove-Item -Path $tempOutFile -Force
        
        # Look for [RESULT] prefix and return it
        foreach ($line in $outContent) {
            if ($line.StartsWith("[RESULT]")) {
                Write-Output $line.Substring(8)
            } else {
                # Forward other standard streams/logs to the caller
                Write-Output $line
            }
        }
    }
} finally {
    if ($isTempScript -and (Test-Path $runScriptPath)) {
        Remove-Item -Path $runScriptPath -Force
    }
}



