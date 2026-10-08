# AutoCAD Cross-Desktop Execution Guide

When running automated agent scripts or background services on Windows, the execution process is often placed in an isolated, custom desktop session (e.g., `agy-...` or a non-interactive service desktop).

Even if the background process runs under the **same user account** and in the **same session ID** as the active user, Windows isolates the Running Object Table (ROT) and window station environments between desktops. Attempting to connect to AutoCAD via `GetActiveObject("AutoCAD.Application")` under this condition fails with a `MK_E_UNAVAILABLE (0x800401E3)` error.

To bypass this desktop isolation security boundary, you must execute a helper process directly inside the interactive desktop (`WinSta0\Default`), where AutoCAD is registered.

---

## Solution & Tooling

A reusable script has been created at [Invoke-AutoCADCommand.ps1](Invoke-AutoCADCommand.ps1) to execute commands, evaluate AutoLISP, or run arbitrary PowerShell scripts within the default interactive desktop.

> [!WARNING]
> **AI / LLM Developer Guidelines:**
> AI agents and LLMs should **NOT** dynamically write `.lsp` (AutoLISP) files to disk to run multi-action sequences. 
> Instead, execute actions **one-by-one sequentially** (e.g., run a command, read the output using the `-ReturnVariable` parameter, and then run the next command based on that output).

---

## Usage Examples

### 1. Send standard AutoCAD commands (One-Way)
To send a command without expecting a return value (e.g., zoom, save, regen):
```powershell
./Invoke-AutoCADCommand.ps1 -Command "_.zoom`rextents`r"
```

### 2. Load a LISP script
To load an external `.lsp` file into the active drawing:
```powershell
./Invoke-AutoCADCommand.ps1 -LispFile "C:\\Path\\To\\script.lsp"
```

### 3. Retrieve results from AutoCAD (Bidirectional)
ActiveX/COM does not support reading the AutoCAD command line directly, but we can write output values to user system variables (like `USERS1` - `USERS5` or `USERI1` - `USERI5`) via AutoLISP, and read them back.

> [!IMPORTANT]
> When executing LISP expressions that contain strings from the Windows shell, you must escape the double quotes with a backslash (`\"`) so they are not stripped by the shell interpreter.

* **Example: Get the current active layer:**
  ```powershell
  ./Invoke-AutoCADCommand.ps1 -LispExpression '(setvar \"USERS1\" (getvar \"CLAYER\"))' -ReturnVariable "USERS1"
  ```
  **Output:**
  ```text
  0
  Success
  ```

* **Example: Evaluate a custom expression:**
  ```powershell
  ./Invoke-AutoCADCommand.ps1 -LispExpression '(setvar \"USERS1\" \"HelloWorld\")' -ReturnVariable "USERS1"
  ```
  **Output:**
  ```text
  HelloWorld
  Success
  ```

### 4. Run a custom PowerShell COM automation script
If you need to perform more complex, multi-step operations using the COM object model, you can write a standalone script and pass it to `-ScriptFile`:
```powershell
./Invoke-AutoCADCommand.ps1 -ScriptFile "C:\\Path\\To\\custom_com_script.ps1"
```

---

## How It Works
1. **Desktop Session Hopping**: Compiles an inline Win32 C# launcher calling `CreateProcess` with `lpDesktop` set to `WinSta0\Default`.
2. **Dynamic Script Generation**: If no `-ScriptFile` is provided, it dynamically compiles a temporary PowerShell script to locate the active AutoCAD instance, execute the SendCommand, and query the return variable if requested.
3. **Asynchronous Command Resolution**: Since AutoCAD's `SendCommand` executes asynchronously, the launcher script uses a smart polling loop to wait for the target variable to be updated before outputting the result.
4. **All-Stream Capturing**: The stdout redirection is managed using the PowerShell all-stream redirection operator (`*>`), allowing standard output, `Write-Host` calls, and errors from the target desktop to bubble up directly to the background terminal.
