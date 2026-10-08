# AutoCAD Electrical Schematic Automation Guide

This guide explains how to programmatically draw schematic rungs, place components, manage attributes, assign wire labels, and update cross-references on the active drawing using the scripts in this folder.

## Core Files

1. **`Invoke-AutoCADCommand.ps1`**: Executes command sequences or LISP expressions in the default interactive desktop station (`WinSta0\Default`) where AutoCAD runs.
2. **`Insert-SmartComponent.ps1`**: Inserts a schematic symbol at a specific coordinate, disables OSNAP snaps temporarily, clears default location values (e.g., `LOC` and `INST`), applies custom attribute key-value pairs, and supports optional horizontal shifting of text attributes (like `DESC1` or `XREFNO`) to prevent overlaps.
3. **`Draw-Rung.ps1`**: Draws a horizontal wire rung at `Y`, inserts `WDDOT` connection dots at the rail intersections (`X=1.25` and `X=11.25`), and loops through a list of components to insert and configure them.

---

## Utility & Diagnostics Scripts

These helper scripts are logged in this folder to assist during automation execution:

1. **`cancel_command.ps1`**: Unblocks AutoCAD programmatically.
   - **How it works:** It locates the active `acad.exe` process, brings its window to the foreground, and sends a sequence of `ESC` key events.
   - **Usage:** Run this if a command is hung, a dialog is blocking execution, or the LISP command line gets stuck in an unclosed parenthesis state (`(_>`).
2. **`query_entities.ps1`**: Inspects the drawing`s ModelSpace database.
   - **How it works:** Connects to AutoCAD via COM and dumps a count of entities grouped by type, along with the most recently added lines, blocks, and text (including their coordinates and layers).
   - **Usage:** Essential for verifying that components are placed at correct coordinates and that wires are broken cleanly.
3. **`check_acad.ps1`**: Diagnoses COM connectivity.
   - **How it works:** Tries to establish connection with the AutoCAD instance via version-specific and generic ProgIDs, and prints the active drawing name and path if successful.
   - **Usage:** Used at startup to verify that AutoCAD is active and responding.

---

## Programmatic Controls and Best Practices

### 1. Wire Labels (Wire Numbers)
To assign wire numbers programmatically without opening interactive dialogs (which can block the execution thread):
- Insert the horizontal wire number block reference `WD_WNH` or vertical wire number block `WD_WNV` at the target wire coordinate.
- Query the `WIRENO` attribute and set its value to the desired label (e.g. `"1"`, `"2"`, `"3"`, etc.).
- Update and redraw the block reference.

### 2. Location Code Visibility
AutoCAD Electrical symbols often default to showing project-level location codes (like `"NBS"`) from their `LOC` and `INST` attributes. To remove these visible labels programmatically:
- Query the `LOC` and `INST` attributes of the block reference after insertion.
- Clear their values by setting them to an empty string (`""`).

### 3. Shifting Overlapping Attributes
In tight or compact schematic layouts (like near vertical neutral rails), coil attribute text (like `DESC1` or `XREFNO` / `XREFNC`) can overlap other components.
- Locate the attribute references on the block reference.
- Move their `InsertionPoint` horizontally to the right of the neutral rail (e.g., `X = 11.5` for a neutral rail at `X = 11.25`).

### 4. Cross-Referencing
Avoid running GUI-bound commands like `AEXREF` in automated environments since they prompt for user action via modal dialogs. Instead, write cross-references directly using COM:
- On child contact components (NO/NC contacts), set the `XREF` attribute to the rung reference of the parent coil (e.g., `"0802"`).
- On parent coils, set `XREFNO` and `XREFNC` attributes to the comma-separated or space-separated rung numbers of their respective child contacts (e.g., `XREFNO = "0803"`, `XREFNC = "0805"`).

---

## How to Draw a Rung (Usage Example)

Create and execute a wrapper PowerShell script like this:

```powershell
# Define Y coordinate and component coordinates
$comps = New-Object System.Collections.ArrayList
$null = $comps.Add(@{ 
    BlockName = "HCR21"; 
    X = 3.25; 
    Attributes = @{ TAG2 = "M1"; DESC1 = "M1 SEAL-IN"; XREF = "0802" } 
})  # NO Contact with cross-reference
$null = $comps.Add(@{ 
    BlockName = "HCR1";  
    X = 8.5; 
    Attributes = @{ TAG1 = "M1"; DESC1 = "FORWARD COIL"; XREFNO = "0803"; XREFNC = "0805" };
    ShiftRightX = 11.5;
    ShiftTags = @("DESC1", "DESC2", "DESC3", "NC", "NO", "XREFNC", "XREFNO")
}) # Coil with shifted attributes

# Execute the Rung Drawer
& "scripts\Draw-Rung.ps1" -Y 18.0 -Components $comps
```

Run the wrapper script using `Invoke-AutoCADCommand.ps1` with the `-ScriptFile` parameter to execute it inside AutoCAD's desktop session.
