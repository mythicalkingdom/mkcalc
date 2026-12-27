# mkcalc plan

The engine plan (steps 1 to 8) is in mksheet/docs/PLAN.md. This is the window.

1. **Skeleton** (done): window with menu, context strip, formatting row, formula bar, grid on a `TSheetModel` (adapter of a mksheet sheet
   to the mkgui `TGridModel`), sheet tabs, status line; new / open / save as ODS, XLSX, CSV, TSV; cut, copy and paste (formulas shift
   when pasted inside the program, text from outside is split on tabs), clear, insert and delete rows, columns and sheets, rename
   sheet, bold / italic / underline, alignment, colours, borders, wrap, number formats, freeze panes, dark colours (next start).
2. Undo and redo (done: mksheet `uUndo`; everything that changes the workbook: cells, formats, rows and columns, freezing, sizes,
   hiding, filters, notes, names, conditional formats, validation, charts, queries, and adding, deleting and renaming sheets).
3. Find and replace, sort (done: Data menu, Sort... with three keys, A to Z and Z to A), filter (done: Data menu, Filter... with conditions, Show All Rows; AutoFilter: Data > Filter > AutoFilter puts a button on each title cell, choose a value or sort; hide rows and columns, Unhide), fill series, paste special (done: Edit menu, Ctrl+Shift+V), column and row sizing by double click, hide and show.
4. Names of ranges and the formula editor's reference picking (click a cell while typing a formula), function wizard.
5. Printing and PDF with a preview (done; still to do: the page layout saved in ODS), document tabs for several workbooks (needs the engine to name sheets per workbook).
6. Charts (done: Insert > Chart, docs/CHARTS.md), conditional formats (done: Format > Conditional Formatting), validation (done: Data > Validation), notes (done: Insert > Note, Shift+F2).
7. The helper interface in the window (done: Helpers menu, docs/HELPERS.md), data connections (PostgreSQL, MySQL) as sheets.
