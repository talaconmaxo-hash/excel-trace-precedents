# Excel Trace Source

**Where did this number come from?**
A small VBA add-in for Excel: click a formula cell and see the exact cell it reads from,
jump there, jump back, and even edit that source cell without leaving the sheet you are on.

![Excel's Trace Precedents selects the whole lookup table; Trace Source goes to the exact cell](docs/images/compare.png)

## Why

In planning and reporting work, one number in a summary is often the end of a long chain of
formulas across sheets and workbooks. When it looks wrong, Excel's *Trace Precedents* only shows
arrows one level at a time, and with lookups (VLOOKUP, HLOOKUP, INDEX...) it points at the whole
table, not the one cell the lookup actually returns.

## What it does

All shortcuts are **Ctrl+Shift+a letter** (on a Mac: the Control key, not Command).

| Action | What happens |
|---|---|
| Click a formula cell | The status bar shows the source cell and its value, e.g. `Source: Data!K4 = 3,928` |
| `Ctrl+Shift+D` | Go to the source cell. The first jump splits the window in two: **the left keeps your starting cell, the right shows the source** |
| `Ctrl+Shift+B` | Back one step |
| `Ctrl+Shift+H` | Home: straight back to the cell you started from |
| `Ctrl+Shift+J` | History: every cell you visited, pick one to go there |
| `Ctrl+Shift+W` | Close the right-hand window; the left one gets its full size back |
| `Ctrl+Shift+N` | Reverse: which formulas in this workbook take their value from the selected cell |
| `Ctrl+Shift+E` | Edit the source cell in a small box, without leaving your sheet. Type `+50` or `-50` to add to what is there. If the source is itself a formula, you can step deeper to the cell that was actually typed in |
| `Ctrl+Shift+Z` | Undo the last `Ctrl+Shift+E` edit (last 30 edits) |

- When a formula reads from several cells, a small list opens: **type the number** of a line (it jumps at once), or use the arrow keys and Enter. Esc cancels.
- While you follow a chain, the status bar shows the path: `Path: Report!B6 (3,928) > Data!K4 > ...`
- Understands **HLOOKUP, VLOOKUP, XLOOKUP, INDEX, OFFSET, INDIRECT**: it finds the exact cell the lookup returns, not the whole table.
- Also handles plain references such as `='Data'!B12` or `SUM(C5:C9)`, other sheets, and other open workbooks.
- Read-only, except `Ctrl+Shift+E` / `Ctrl+Shift+Z`, which change only the one cell you confirm.

## Install

Desktop Excel. Built and tested on **Excel for Mac (Microsoft 365)**; it should also run on Windows,
but that has not been tested yet, so feedback is welcome. VBA does not run in Excel on the web.

![Install in 5 steps](docs/images/install.png)

1. Download `src/TraceSource.bas` and `src/CTraceEvents.cls`.
2. **Create your Personal Macro Workbook** (skip if you have one): **Tools › Macro › Record New Macro…**,
   set *Store macro in* to **Personal Macro Workbook**, OK, then **Tools › Macro › Stop Recording**.
   This hidden workbook opens with Excel, so the tool works in every file and your own files stay `.xlsx`.
3. Open **Tools › Macro › Visual Basic Editor**, click **VBAProject (PERSONAL.XLSB)**, then
   **File › Import File…** and import both files. Save (Cmd+S).
4. **Create the pick list once:** turn on *Excel › Preferences › Security › Trust access to the VBA project object model*,
   run the macro **BuildPicker** (**Tools › Macro › Macros…**), then turn that setting off again. The list window stays.
   Without this step everything still works; you type the number in a plain input box instead.
5. Run the macro **TraceOn**. From now on it starts by itself whenever Excel opens. `TraceOff` turns it off.

**Windows:** record the macro from **View › Macros › Record Macro**, open the editor with `Alt+F11`,
save with `Ctrl+S`; the trust setting is under **File › Options › Trust Center › Trust Center Settings › Macro Settings**.

**As an add-in instead:** import both files into a new workbook, run **BuildPicker**, save it as
**Excel Add-in (`.xlam`)**, then switch it on under **Tools › Excel Add-ins** (Windows: **File › Options › Add-ins**).

**Updating:** in the editor, right-click the `TraceSource` module › **Remove** (answer **No** to export),
import the new `src/TraceSource.bas`, save, run **TraceOn**. Keep `CTraceEvents` and `frmPick`.

## Try it

Open [`examples/TraceSource-demo.xlsx`](examples/TraceSource-demo.xlsx) (made-up numbers), go to the
**Report** sheet, click a number in column B, C or D and press `Ctrl+Shift+D`.
Column D reads two cells, so it opens the pick list.

## Good to know

- If the source is in a **closed workbook**, open that workbook first.
- `Ctrl+Shift+N` searches the **current workbook** only.
- Like any macro that edits cells, `Ctrl+Shift+E` clears Excel's normal Undo list; use `Ctrl+Shift+Z` instead.
- Two windows side by side do not work while Excel is in **full-screen** mode (Mac: Control+Cmd+F to leave it).

---

## Feedback

Found a formula it can't trace, or have an idea? Please open an [Issue](../../issues).
