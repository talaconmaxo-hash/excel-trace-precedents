# Trace Source: trace precedents in Excel, down to the exact lookup cell

**Where did this number come from?**
A small VBA add-in for Excel: click a formula cell and see the exact cell it reads from,
jump there, jump back, and even edit that source cell without leaving the sheet you are on.
Free, and it runs in desktop Excel on **Windows and Mac**.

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
| `Ctrl+Shift+D` | Go to the source cell |
| `Ctrl+Shift+B` | Go back to where you jumped from (remembers the last 50 jumps) |
| `Ctrl+Shift+N` | Reverse: which formulas in this workbook take their value from the selected cell |
| `Ctrl+Shift+E` | Edit the source cell in a small box, without leaving your sheet. If the source is itself a formula, you can step deeper to the cell that was actually typed in |
| `Ctrl+Shift+Z` | Undo the last `Ctrl+Shift+E` edit (last 30 edits) |

- When a formula reads from several cells, a small box lists them: **type the number** of the line and press Enter. Long lists come in pages; type `+` for the next page.
- Understands **HLOOKUP, VLOOKUP, XLOOKUP, INDEX, OFFSET, INDIRECT**: it finds the exact cell the lookup returns, not the whole table.
- Also handles plain references such as `='Data'!B12` or `SUM(C5:C9)`, other sheets, and other open workbooks.
- Read-only, except `Ctrl+Shift+E` / `Ctrl+Shift+Z`, which change only the one cell you confirm.

## Install

Desktop Excel on **Windows or Mac**, about 2 minutes, once. (VBA does not run in Excel on the web.)

![Install in 4 steps](docs/images/install.png)

| Step | Windows | Mac |
|---|---|---|
| 1. Download | `src/TraceSource.bas` and `src/CTraceEvents.cls` | same |
| 2. Personal Macro Workbook (skip if you have one) | **View › Macros › Record Macro…**, *Store macro in*: **Personal Macro Workbook**, OK, then **View › Macros › Stop Recording** | **Tools › Macro › Record New Macro…**, *Store macro in*: **Personal Macro Workbook**, OK, then **Tools › Macro › Stop Recording** |
| 3. Import | `Alt+F11`, click **VBAProject (PERSONAL.XLSB)**, **File › Import File…** both files, `Ctrl+S` | **Tools › Macro › Visual Basic Editor**, click **VBAProject (PERSONAL.XLSB)**, **File › Import File…** both files, `Cmd+S` |
| 4. Turn on | `Alt+F8`, pick **TraceOn**, Run | **Tools › Macro › Macros…**, pick **TraceOn**, Run |

The Personal Macro Workbook is a hidden workbook that opens with Excel, so the tool works in every file
and your own files stay `.xlsx`. From now on Trace Source starts by itself whenever Excel opens; `TraceOff` turns it off.

**Tested on Excel for Mac (Microsoft 365) so far.** If you try it on Windows, please tell me how it went in
[Issues](../../issues), even just "it works". That helps everyone.

**As an add-in instead:** import both files into a new workbook, save it as **Excel Add-in (`.xlam`)**,
then switch it on under **File › Options › Add-ins** (Windows) or **Tools › Excel Add-ins** (Mac).

**Updating:** in the editor, right-click the `TraceSource` module › **Remove** (answer **No** to export),
import the new `src/TraceSource.bas`, save, then quit and reopen Excel. Keep `CTraceEvents`.

## Try it

Open [`examples/TraceSource-demo.xlsx`](examples/TraceSource-demo.xlsx) (made-up numbers), go to the
**Report** sheet, click a number in column B, C or D and press `Ctrl+Shift+D`.
Column D reads two cells, so it asks which one: type 1 or 2.

## Good to know

- If the source is in a **closed workbook**, open that workbook first.
- `Ctrl+Shift+N` searches the **current workbook** only.
- Like any macro that edits cells, `Ctrl+Shift+E` clears Excel's normal Undo list; use `Ctrl+Shift+Z` instead.

---

## Feedback

Found a formula it can't trace, or have an idea? Please open an [Issue](../../issues).
