# Doc Tools Add-in — Installation Guide
## Formatting and Worksheet Utilities for Excel
### Free to use and distribute

---

## What You Get

| Feature | Details |
|---|---|
| Format as Input | Yellow background with borders — marks hardcoded input cells |
| Format as Decision | Green background with borders — marks decision variable cells |
| Format as Output | Grey background, bold, thick borders — marks calculated output cells |
| Formula Comment | Adds each cell's formula as a comment — useful for documentation |
| Footer | Applies a standard footer: filename/sheet, username, date/time |
| Grid and Headings | Sets print settings: gridlines, row/column headings, centered |
| List Formulas | Creates a new sheet listing all formulas on the current sheet |
| Quick Map | Creates a colour-coded sheet map: F=formula, T=text, N=number |
| Formula Functions | Worksheet functions: GetFormula, GetFormulaT, GetFormulaD, ShowFormula |
| Cross-platform | Works on Excel for Windows and Mac (Excel 365) |

---

## Option A — Quick Install (Recommended)

1. Download `DocTools.xlam`
2. Open Excel → **File → Options → Add-ins**
3. At the bottom, set **Manage: Excel Add-ins** → click **Go…**
4. Click **Browse…** → navigate to `DocTools.xlam` → click **OK**
5. Make sure the checkbox next to **Doc Tools** is ticked → **OK**
6. A new **"Doc Tools"** tab appears in your Excel ribbon

> **Note:** When you first open Excel after installing, you may see a security warning about macros. Click **Enable** to allow the add-in to run.

>**Note:** You may need to locate `DocTools.xlam`, right click, select properties and check unblock in the dialog box.

---

## Option B — Build It Yourself from Source

Use this option if you want to inspect, modify, or repackage the code yourself.

### Step 1: Create the .xlam file

1. Open a **new, blank** Excel workbook
2. Press **Alt+F11** (Windows) or **Option+F11** (Mac) to open the VBA editor
3. In the Project Explorer, right-click your project → **Insert → Module**
4. Go to **File → Import File** (Ctrl+M on Windows) and import `Module1.bas`
5. Delete the empty default module created in step 3
6. Close the VBA editor
7. **File → Save As** → choose file type: **Excel Add-in (*.xlam)**
8. Name it `DocTools.xlam` and save

### Step 2: Add the Ribbon button via RibbonX Editor

1. Download the free **Office RibbonX Editor**:
   https://github.com/fernandreu/office-ribbonx-editor/releases
2. **Close Excel completely** — RibbonX Editor requires Excel to be closed to save
3. Open `DocTools.xlam` in RibbonX Editor
4. Click **Insert → Office 2010+ Custom UI Part**
5. Paste the contents of `customUI14.xml` into the editor
6. Click **Validate** — should show no errors
7. Click **Save**
8. Close RibbonX Editor

### Step 3: Install the add-in

Follow the same steps as Option A above.

---

## How to Use

### Formatting Buttons

All three formatting buttons work on whatever cells are currently selected.

| Button | Shortcut | Effect |
|---|---|---|
| Input | Ctrl+Shift+I | Yellow background, thin borders on all sides |
| Decision | Ctrl+Shift+D | Green background, thin borders on all sides |
| Output | Ctrl+Shift+O | Grey background, bold text, thick borders on all sides |

Simply select one or more cells, then click the button (or use the keyboard shortcut).

### Utility Buttons

**Formula Comment**
Select one or more cells containing formulas, then click. Each cell gets a comment showing its formula — useful for printing or sharing models where you want the logic visible without clicking into cells.

**Footer**
Click to apply a standard footer to the active sheet. No selection needed. The footer contains:
- Left: filename and sheet name
- Centre: your Excel username
- Right: current date and time (printed at time of printing)

**Grid and Headings**
Click to apply standard print settings to the active sheet. Sets gridlines on, row/column headings on, comments printed in place, and horizontally centred. No selection needed.

**List Formulas**
Click to create a new sheet in the current workbook listing every formula on the active sheet. The new sheet shows the cell address, formula text, and current value for each formula cell. Column widths are auto-fitted.

**Quick Map**
Click to create a new sheet showing a colour-coded overview of the active sheet. Each cell is marked with a letter and colour:
- **F** (red) — formula cells
- **T** (green) — text constant cells
- **N** (yellow) — numeric constant cells

Useful for quickly understanding the structure of an unfamiliar spreadsheet.

---

## Worksheet Functions

These functions can be used directly in any cell formula once the add-in is loaded.

| Function | Usage | Returns |
|---|---|---|
| `GetFormula(cell)` | `=GetFormula(A1)` | The formula in the referenced cell as text |
| `GetFormulaT(cell)` | `=GetFormulaT(A1)` | Same as GetFormula, but prefixes with `'` and wraps array formulas in `{}` |
| `GetFormulaD(cell)` | `=GetFormulaD(A1)` | Cell address and formula combined, e.g. `A1: =SUM(B1:B10)` |
| `ShowFormula(cell)` | `=ShowFormula(A1)` | Formula if the cell contains one, blank otherwise |

These are useful for creating formula auditing sheets or documentation alongside your model.

---

## Compatibility

| Platform | Status |
|---|---|
| Excel 365 (Windows) | ✅ Fully supported |
| Excel 365 (Mac) | ✅ Fully supported |
| Excel 2016+ (Windows) | ✅ Should work |
| Excel 2016+ (Mac) | ✅ Should work |
| Google Sheets | ❌ Not supported |

---

## License

This tool is free to use, modify, and distribute. No attribution required.
If you improve it, consider sharing your changes!

---

## Troubleshooting

**"Macros are disabled" warning**
→ Go to File → Options → Trust Center → Trust Center Settings → Macro Settings → select "Disable all macros with notification", then re-open the file and click Enable when prompted.

**Doc Tools tab doesn't appear after installation**
→ Make sure the add-in is checked in File → Options → Add-ins → Excel Add-ins. Also try closing and fully restarting Excel.

**Formula Comment does nothing**
→ Make sure you have selected cells that actually contain formulas. The macro skips cells with plain values.

**List Formulas shows "No Formulas"**
→ The active sheet contains no formula cells. Switch to a sheet that has formulas before clicking.

**Quick Map creates a blank sheet**
→ The active sheet may contain no data, or all cells may be empty. Make sure you are on a sheet with content before clicking.

**Worksheet functions return #NAME?**
→ The add-in is not loaded. Go to File → Options → Add-ins → Excel Add-ins and make sure Doc Tools is checked.
