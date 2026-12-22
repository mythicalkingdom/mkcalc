# Charts

Select the cells to chart, headings included (or just click somewhere inside the block), then Insert > Chart... or the Chart
button of the Insert tools. The window shows the chart as you change it:

* **Chart type** - column, bar, line, area, pie, scatter (XY), column and line, doughnut, radar (net), bubble or stock.
* **Data cells** - a block such as `A1:D7`, or on another sheet `Sheet2.A1:D7`.
* **Series are in** - columns or rows, and whether the first row and first column hold names or labels. These are guessed from
  the cells.
* **Titles**, **Legend** (none, right, bottom, top), **Stacked** (column, bar, area, column and line),
  **As percentages** (stacked column, bar and area), **3D look** (column, bar, line, area, pie) and **Show the values**.

## One series at a time

Under the preview, choose a **Series**, then:

* **Colour** - from the palette; **Automatic** goes back to the usual one. Not for pie, doughnut and stock charts.
* **Trend line** - a dashed line fitted through the values: linear, exponential, logarithmic, power, or a moving average of 3.
  For column, bar, line, column and line, and scatter charts that are not stacked or 3D. Exponential and power trends leave out
  values of zero or less; logarithmic and power trends leave out x values of zero or less.
* **Right-hand axis** - measure this series on a scale of its own, for numbers of a very different size. For column, line,
  column and line, and scatter charts (column charts not stacked, nothing 3D), when at least one series stays on the left.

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
| copy, cut | Ctrl+C, Ctrl+X while it is selected |
| paste | Ctrl+V: at the cell under the cursor, on this or another sheet; a little aside if a chart is selected |
| let go | Esc, or click a cell |

Charts follow their cells: they redraw when values change, and their ranges move when rows or columns are inserted or deleted.
Ctrl+Z undoes adding, changing, moving and removing a chart. Charts are printed and included in PDF export; one that crosses a
page edge carries on to the next page.

A pasted chart shows the same cells as the one it was copied from. A copied chart can be pasted within the same window and
workbook; other programs receive a picture of it.

## Files

Charts are saved in `.ods` and `.xlsx` files (not CSV / TSV, which hold only values). The `.ods` and `.xlsx` files have been
checked with LibreOffice, and the `.xlsx` files with Microsoft Excel (`tools/excel-check.sh`).

In a column chart with a right-hand axis, Excel draws the right-hand columns over the left-hand ones; mkcalc and LibreOffice
put them side by side.

When reading a file made by another program, only the eleven types above are kept, with their data, titles, legend, stacking,
value labels, series colours, trend lines and right-hand axes. Other kinds of chart and other formatting are lost if you save the file again. A chart made of
separate ranges that are not one row or one column each is not kept.

## Not there yet

A title for the right-hand axis, trend line equations, a choice of moving average length, pasting a chart into another workbook.

The 3D look is a flat drawing with depth: it cannot be turned, and other programs draw it in their own perspective.
