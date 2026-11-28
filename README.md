# Excel Trace Source

**Where did this number come from?**
A small VBA add-in for Excel: click a formula cell and see the exact cell it reads from,
jump there, jump back, and even edit that source cell without leaving the sheet you are on.

![Excel's Ctrl+[ selects the whole lookup table; Trace Source goes to the exact cell](docs/images/compare.png)

## Why

In planning and reporting work, one number in a summary is often the end of a long chain of
formulas across sheets and workbooks. When it looks wrong, Excel's *Trace Precedents* only shows
arrows one level at a time, and with lookups (VLOOKUP, HLOOKUP, INDEX...) it points at the whole
table, not the one cell the lookup actually returns.

## What it does

| Action | What happens |
|---|---|
| Click a formula cell | The status bar shows the source cell and its value |
| `Ctrl+Shift+D` | Go to the source cell (if there are several, pick one from a list) |
| `Ctrl+Shift+B` | Go back to where you jumped from (remembers up to 50 jumps) |
| `Ctrl+Shift+N` | Reverse: which formulas in this workbook take their value from the selected cell |
| `Ctrl+Shift+E` | Edit the source cell in a small box, without leaving your sheet. If the source is itself a formula, you can step deeper to the cell that was actually typed in |
| `Ctrl+Shift+Z` | Undo the last `Ctrl+Shift+E` edit (last 30 edits) |

- Understands **HLOOKUP, VLOOKUP, XLOOKUP, INDEX, OFFSET, INDIRECT**: it finds the exact cell the lookup returns, not the whole table.
- Also handles plain references such as `='Data'!B12` or `SUM(C5:C9)`, other sheets, and other open workbooks.
- Read-only, except `Ctrl+Shift+E` / `Ctrl+Shift+Z`, which change only the one cell you confirm.

## Install

Desktop Excel (Mac or Windows). VBA does not run in Excel on the web.

![Install in 5 steps: download, open the VBA editor, import both files, save as an add-in, use it](docs/images/install.png)

1. Download `src/TraceSource.bas` and `src/CTraceEvents.cls`.
2. Open the Visual Basic Editor
   (Windows: `Alt+F11`; Mac: **Tools › Macro › Visual Basic Editor**).
3. Select a workbook (a new blank one is fine), then **File › Import File…** and import both files.
4. Save that workbook as an **Excel Add-in (`.xlam`)** and turn it on in the Add-ins dialog,
   or keep the code in your Personal Macro Workbook.
5. It turns on automatically when the file opens. You can also run the macros `TraceOn` / `TraceOff`.

## Good to know

- If the source is in a **closed workbook**, open that workbook first.
- `Ctrl+Shift+N` searches the **current workbook** only.
- Like any macro that edits cells, `Ctrl+Shift+E` clears Excel's normal Undo list; use `Ctrl+Shift+Z` instead.

---

## Feedback

Found a formula it can't trace, or have an idea? Please open an [Issue](../../issues).
