# Doc Tools Add-in — Installation Guide
## Formatting and Worksheet Utilities for Excel
### Free to use and distribute

---

## What You Get

| Feature | Details |
|---|---|
| Input | Cream fill, blue font, gold bar on the left — marks hardcoded inputs |
| Output | Blue-gray fill, bold, slate bar on the left — marks key results (bolds the row label too) |
| Decision | Pale green fill, green bar on the left — marks decision variables (e.g. Solver) |
| Section Header | Dark slate band with bold white text across a header row |
| Total | Thin line above, double line below |
| Clean Labels | Resets label cells to plain, left-aligned text |
| Color Code | Typed numbers blue, cross-sheet links green, other formulas black |
| Number Format | Money, Rate/Price, Count and Percent formats; negatives in parentheses, zeros as – |
| Legend | Inserts a key to the color system at the selected cell |
| Paste Names | Lists every named range at the selected cell, with live values |
| Sheet Setup | Gridlines off, spacer column A, panes frozen at the selected cell |
| Formula Comment | Adds each cell's formula as a comment — useful for documentation |
| Footer | Applies a standard footer: filename/sheet, username, date/time |
| Grid and Headings | Sets print settings: gridlines, row/column headings, centered |
| List Formulas | Creates a new sheet listing all formulas on the current sheet |
| Quick Map | Creates a color-coded sheet map and flags numbers typed into formulas |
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
6. With the custom UI part selected, click **Insert Icons…** and choose the three files in the `icons/` folder (`icoInput.png`, `icoOutput.png`, `icoDecision.png`). Keep their file names: the ribbon finds each icon by name
7. Click **Validate** — should show no errors
8. Click **Save**
9. Close RibbonX Editor

### Step 3: Install the add-in

Follow the same steps as Option A above.

---

## How to Use

The **Doc Tools** tab has three groups. Large buttons are the everyday ones.

| Group | Large | Small |
|---|---|---|
| Format | Input, Output, Number Format | Decision, Section Header, Total, Color Code, Clean Labels |
| Document | Formula Comment, Quick Map | Legend, Paste Names, List Formulas |
| Sheet | | Sheet Setup, Footer, Grid and Headings |

### Formatting Buttons

Every formatting button works on the cells you select — nothing guesses which
cells are inputs or outputs. Select, then click. Formatting buttons keep your
workbook's font; they only change fill, font color, bold and borders.

| Button | Shortcut | Effect |
|---|---|---|
| Input | Ctrl+Shift+I | Fill `#FFF9E6`, font `#2F5597`, right-aligned. Thick gold (`#F4B400`) bar on the left; thin `#F3E3B3` lines elsewhere |
| Output | Ctrl+Shift+O | Fill `#E7ECF1`, bold black font, right-aligned. Thick slate (`#2F3E4E`) bar on the left; thin `#C9D3DD` lines elsewhere. Also bolds the row label (the nearest text cell to the left) |
| Decision | Ctrl+Shift+D | Fill `#E2EFDA`, font `#375623`. Thick green (`#548235`) bar on the left |
| Section Header | — | Fill `#2F3E4E`, bold white font. Select the header row across the label **and** value columns, or select just one cell and the band stretches across the surrounding table. Cells are never merged |
| Total | — | Thin line above, double line below. Fill and font are left alone |
| Clean Labels | — | Removes fill, borders, bold, italic and color; left-aligns; trims stray spaces from typed text |

**Tip:** select a whole block of inputs (e.g. `C4:C12`) and click once, so the
gold bar runs down the block unbroken. Hold Ctrl to select several blocks — each
gets its own bar.

On a Mac, macro shortcuts use **Option+Cmd** instead of Ctrl+Shift.

> Like all macros, these can't be undone with Ctrl+Z. Clean Labels is the quickest way to start a cell over.

### Color Code

Click any single cell and click **Color Code** to color the whole sheet, or select a range to color just that range. Font colors follow the usual modeling convention:

| Cell holds | Font color |
|---|---|
| A typed number (hardcoded input) | Blue `#2F5597` |
| A formula pointing at another sheet or workbook, including through a named cell or Excel table that lives on another sheet (`=GrowthRate`, `=SalesTable[Units]`) | Green `#008000` |
| Any other formula | Black |

Text and empty cells are left alone, and so are Section Header bands, so their white text stays readable.

### Number Format

Pick a format from the **Number Format** menu. All four put negatives in
parentheses and show zero as a dash, and positives get a trailing space so they
line up with the parentheses.

| Menu item | Use for | Shows |
|---|---|---|
| Money | Dollar amounts | `$1,235` `($1,235)` `–` |
| Rate / Price | Unit prices, hourly rates | `$12.50` `($12.50)` `–` |
| Count | Units, headcount | `1,235` `(1,235)` `–` |
| Percent | Growth, margins | `12.5%` `(12.5%)` `–` |

The `$` sits right next to the number, unlike Excel's Accounting format, which
pushes it to the left edge of the cell.

### Document and Sheet Buttons

**Legend**
Select a cell and click. A small key is inserted there showing what Input,
Output, link and formula cells look like, using the add-in's own styles. A
Decision row is added only if the sheet has Decision cells. Put it at the top
of a model so anyone reading it knows the color convention.

**Paste Names**
Select a cell and click. Every named range in the workbook is listed there,
sorted by name:

| Name | Refers to | Value |
|---|---|---|
| GrowthRate | =Inputs!$C$4 | 5.0% |
| TaxRate | =Inputs!$C$5 | 21.0% |

The Value column is live (each cell is a formula such as `=GrowthRate`), so it
stays current as the model changes. Multi-cell ranges show their size instead
of a value. Excel's hidden internal names (print areas, filters) are skipped.
Same idea as Formulas → Use in Formula → Paste Names → Paste List, without the
hunting.

**Sheet Setup**
Select the first cell below and to the right of your headers (for example C5),
then click:
- gridlines off
- column A narrowed to a spacer (left alone if column A has anything in it)
- panes frozen at the selected cell, so headers stay visible (select A1 to unfreeze)
- zoom 100%


**Formula Comment**
Select one or more cells containing formulas, then click. Each cell gets a comment showing its formula — useful for printing or sharing models where you want the logic visible without clicking into cells.

**Footer**
Click to apply a standard footer to the active sheet. No selection needed. The footer contains:
- Left: filename and sheet name
- Center: your Excel username
- Right: current date and time (printed at time of printing)

**Grid and Headings**
Click to apply standard print settings to the active sheet. Sets gridlines on, row/column headings on, comments printed in place, and horizontally centered. No selection needed.

**List Formulas**
Click to create a new sheet in the current workbook listing every formula on the active sheet. The new sheet shows the cell address, formula text, and current value for each formula cell. Column widths are auto-fitted.

**Quick Map**
Click to create a new sheet showing a color-coded map of the active sheet. Each cell is marked with a letter in the same position as the original, and a key sits to the right of the map:

| Letter | Means | Looks like |
|---|---|---|
| **N** | Typed number | Cream, blue letter (like Input cells) |
| **F** | Formula | Light gray |
| **L** | Formula linking to another sheet or workbook (directly, or through a name or table) | Pale green, green letter |
| **T** | Text | Plain, gray letter |
| **H** | Formula with a number typed into it, e.g. `=B4*1.05` | **Orange, bold** |

**H** is the one to look at. A number typed into a formula doesn't update when
you change your inputs, so the model silently keeps the old value. Move the
number into its own input cell and point the formula at it.

To avoid false alarms, H ignores 0, 1, 12 and 100, powers like `^2`, digits
inside references and names (`A1`, `LOG10`), text in quotes, and arguments of
structural functions such as `ROUND(x, 2)`, `INDEX(range, 3)`,
`VLOOKUP(..., 3, FALSE)` and `DATE(2026, 1, 1)`.

Useful for checking your own model before you send it, or for understanding an unfamiliar spreadsheet.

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

**Legend or Paste Names asks to overwrite cells**
→ The block it needs already has content. Click Cancel, select an empty area, and try again.

**Formula Comment does nothing**
→ Make sure you have selected cells that actually contain formulas. The macro skips cells with plain values.

**List Formulas shows "No Formulas"**
→ The active sheet contains no formula cells. Switch to a sheet that has formulas before clicking.

**Quick Map creates a blank sheet**
→ The active sheet may contain no data, or all cells may be empty. Make sure you are on a sheet with content before clicking.

**Worksheet functions return #NAME?**
→ The add-in is not loaded. Go to File → Options → Add-ins → Excel Add-ins and make sure Doc Tools is checked.
