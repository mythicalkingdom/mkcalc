# Charts

Select the cells to chart, headings included (or just click somewhere inside the block), then Insert > Chart... or the Chart
button of the Insert tools. The window shows the chart as you change it:

* **Chart type** - column, bar, line, area, pie, scatter (XY), column and line, doughnut, radar (net), bubble or stock.
* **Data cells** - a block such as `A1:D7`, or on another sheet `Sheet2.A1:D7`.
* **Series are in** - columns or rows, and whether the first row and first column hold names or labels. These are guessed from
  the cells.
* **Titles**, **Legend** (none, right, bottom, top), **Stacked** (column, bar, area, column and line),
  **As percentages** (stacked column, bar and area), **3D look** (column, bar, line, area, pie) and **Show the values**.

A pie shows the first series only. A scatter chart takes its x values from the first column (or row). Cells without a number
leave a gap.

| Type | The cells |
|---|---|
| column and line | as for columns; the last series is the line |
| doughnut | as for columns; each series is a ring, the first one inside |
| radar | as for columns; each category is a spoke (three or more) |
| bubble | x values, then a pair for each series: y values and sizes (the area of a bubble follows its size) |
| stock | dates or names, then high, low, close; or open, high, low, close (the order of the columns matters) |
| stock with volume | dates or names, the volume, then the prices as above; tick **The first series is the volume** |

## On the sheet

| To | Do |
|---|---|
| select | click the chart |
| move | drag it, or use the arrow keys (Shift: bigger steps) |
| resize | drag one of the squares |
| change | double-click it, or Enter |
| remove | Delete or Backspace |
| let go | Esc, or click a cell |

Charts follow their cells: they redraw when values change, and their ranges move when rows or columns are inserted or deleted.
Ctrl+Z undoes adding, changing, moving and removing a chart. Charts are printed and included in PDF export; one that crosses a
page edge carries on to the next page.

## Files

Charts are saved in `.ods` and `.xlsx` files (not CSV / TSV, which hold only values). The `.ods` and `.xlsx` files have been
checked with LibreOffice; `.xlsx` has not been checked with Microsoft Excel.

When reading a file made by another program, only the eleven types above are kept, with their data, titles, legend, stacking,
value labels and series colours. Other kinds of chart and other formatting are lost if you save the file again. A chart made of
separate ranges that are not one row or one column each is not kept.

## Not there yet

Copying and pasting a chart, choosing series colours in the window, secondary axes, trend lines.

The 3D look is a flat drawing with depth: it cannot be turned, and other programs draw it in their own perspective.
