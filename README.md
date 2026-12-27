# mkcalc

A spreadsheet for the desktop (Free Pascal, Lazarus / LCL), sibling of [mkwrite](../mkwrite) and [mkpresent](../mkpresent), in the
same flat look. Native format ODS (OpenDocument); it also reads and writes XLSX and CSV / TSV. Formulas are OpenFormula, with the
sheet size of Calc (16384 columns, 1,048,576 rows). GPL-3.0-or-later.

* The engine is [mksheet](https://github.com/mythicalkingdom/mksheet) (cells, formulas, the dependency calculator, number formats,
  styles, ODS / XLSX / CSV, the helper interface); the widgets are [mkgui](https://github.com/mythicalkingdom/mkgui) (the grid,
  menus, tabs). Both are git submodules.
* The classic keyboard-driven spreadsheet with the older macro language is a different program: mkspread (`mkspreadt` in a terminal).

## The window

Menu bar, then two rows of tools: the top one follows the menu you opened and the mode you are in (the tools of that menu as
buttons; while you type a formula, the functions), the one under it is always there (bold, italic, colours, alignment, borders,
number formats). Then the name box and the formula bar, the grid, the sheet tabs and a status line (count, sum and average of the
selection).

## Right-click menus, selecting and sizing

Right-clicking a cell, a column or row heading, or a sheet tab brings up the usual commands there; the menu key and Shift+F10 do
the same for the active cell. Clicking a heading selects the whole column or row (Shift extends it, dragging takes several), and
the corner above the row numbers selects everything. Ctrl+Space and
Shift+Space select the columns or rows of the selection, Ctrl+PgUp and Ctrl+PgDn change sheet, and a double click on the fill
handle fills down as far as the column beside goes. Format > Columns > Column Width and Format > Rows > Row Height (also on the heading menus) take a
figure as Excel does: characters for a column (8.43 is a plain one), points for a row; 0 hides. Fit Column Width and Fit Row
Height apply to everything selected.

## Fonts and Format Cells

The font and its size are the first two boxes of the formatting bar. Format > Cells (Ctrl+1, and on the right-click menu) has the
number format as a code like Excel's (pick one from the list or write your own; an example shows what it gives), the position
across and up and down, indent, wrapping, and bold, italic, underline and strikethrough (also Ctrl+5). Only what you change there
is put onto the selection.

Merge and Centre (the Merge button, the Format and right-click menus) joins the selected cells into one; it keeps one value and
asks first when there are several. Used on merged cells it takes them apart. The .0+ and .0- buttons show one decimal place more
or fewer. Formats on a whole column or row go to the rows in use, and at least the first 1,000.

## While a formula is typed

The functions whose names start as the word being typed are listed below the cell: the arrows choose, Tab (or a click) writes it
in with its bracket, Escape closes the list. Inside a function its arguments show, with the number of the one being typed. F4
changes a reference between A1, $A$1, A$1 and $A1.

## Duplicates and text in one column

Data > Data Tools > Remove Duplicates keeps the first of the rows that are the same in the columns you tick (as they show, capitals aside).
Data > Data Tools > Text to Columns cuts the text of the selected cells of one column at tabs, semicolons, commas, spaces or another character
into the columns to the right, showing what the first cell becomes, and asks before writing over anything.

## Small things

A double click on a sheet tab renames it and the + after the last tab adds a sheet. Text typed into a cell is finished from the
entries above and below when only one begins that way. Ctrl+G goes to the name box (an address, a range or a name), Ctrl+` shows
formulas instead of results, Ctrl+Space and Shift+Space select whole columns and rows, Ctrl+Shift+L switches the AutoFilter, and Ctrl+Shift+1, 4 and 5 give thousands, currency and percent.

Numbers and dates may be typed as they are written: `1,234.50`, `$1,200`, `15%`, `(25)` for -25, `3/4/2026` (month, day,
year), `4-Mar`, `March 4, 2026`, with the format to match. A code with leading zeros (`007`) and a fraction such as `1/2` stay
text; so does anything in a cell formatted `@`, or typed after an apostrophe. `15` typed into a percent cell means 15%,
and a formula that only lacks its closing brackets gets them.

## Protected sheets, groups and tab colours

Data > Protect Sheet keeps locked cells from being changed, with or without a password; Format Cells says which cells
are locked (all are unless unticked) and can hide a formula. Protected Excel sheets open protected.

Data > Group and Outline > Group puts the selected rows or columns in a group, which gets a button in the headings to fold it away
(Alt+Shift+Right and Alt+Shift+Left group and ungroup). A tab's right-click menu has Tab Colour, and tabs can be dragged
into another order. Groups, protection and tab colours are kept in .xlsx files, not yet in .ods.

View > Gridlines turns the lines between cells off and on, and Insert > Page Break starts a new printed page at a cell.
These, the zoom and usual row and column sizes of each sheet, hidden zeros and the sheet the file was saved on are
kept in .xlsx files.

**Insert > Cells > Copied Cells** (also on the right-click menu) makes room and puts what was copied there, moving the cells
below down, or whole rows or columns aside when those were copied. After *Cut* the cells move and the gap closes, which
is the quick way to reorder rows.

**Links**: **Insert > Link...** (Ctrl+K) puts a web or mail address, or a place in the workbook such as `Sheet2!A1`, on
the selected cells. **Ctrl+click** a link to follow it, or right-click for *Open Link*. Links from Excel files work the
same way. A link to another spreadsheet opens it; links to other kinds of file are shown but not run. Both `.xlsx` and `.ods` files
keep links.

**Several areas**: **Ctrl+click** or Ctrl+drag (on cells or on row and column headings) adds to the selection. Formatting,
Clear, deleting or inserting rows and columns, and the sum in the status bar work on all of them. Cut and copy need a
single area.

## Keys for entering data

Enter after tabbing along a row goes back under the cell where you began. Backspace starts a cell afresh, F2 edits it.
Ctrl+' repeats what the cell above holds, Ctrl+Shift+' its value. With whole rows or columns selected, Ctrl+Plus inserts
and Ctrl+Minus deletes them (otherwise those zoom); Ctrl+Shift+Plus asks what to insert. Ctrl+9 hides rows and
Ctrl+Shift+9 shows them again, Shift+F11 adds a sheet and F12 is Save As.

## Moving and repeating looks

Drag the selection by its edge to move it (formulas that use the cells follow), or with Ctrl to copy it. The Paint button is the
format painter: select what looks right, click it, then select where that look should go. Paste Special can paste column widths.
Pasting a copied block onto a selection that holds it a whole number of times fills the selection.

## Build

    git clone --recurse-submodules <this repo>
    make gui      # build/mkcalc (lazbuild, BGRABitmap, BGRAControls)
    make test     # mksheet's tests, then the window's checks under xvfb

`mkcalc --selftest [--shot file.png]` drives the window (typing, formulas, copy and paste, insert and delete, sheets, saving and
reopening as ODS, XLSX and CSV, the tool strip) and can save a picture of it.

## Helper programs

Helpers > Helper Programs... adds commands from your own programs, which return one value or a block of cells;
Helpers > Run Again repeats one later. See
docs/HELPERS.md; an example is in tools/helpers/example.py (installed as /usr/share/mkcalc/helpers/example.py).

## Database queries

Data > Database > Database Query... fills cells from an SQL query on PostgreSQL, MariaDB/MySQL or SQLite, with a list of the tables and columns to pick from and a query builder. See docs/DATABASE.md.

## Unsaved work

While there are unsaved changes mkcalc writes a recovery copy of each such workbook every minute, into `recovery/` in its
settings folder; your own files are only written when you save. If mkcalc or the computer stops unexpectedly, the next start
offers to open what was unsaved. Saving, closing or quitting removes the copies. `autosave=` in `mkcalc.ini` sets the seconds
between copies (0 turns them off).

## Several workbooks

New and Open add a tab, shown under the formula bar when two or more workbooks are open; opening a file that is already open
goes to its tab. Each keeps its own sheets, undo, cursor and unsaved mark. File > Close (Ctrl+W) or the cross on a tab closes
one, Ctrl+Tab goes to the next, and Quit asks about each that has changes. *New Window* still starts a separate window.

A formula can read a sheet of another workbook: `='[Prices.xlsx]Sheet1'.B2`, or a range of it in `SUM`, `VLOOKUP` and the
rest. Type `=` and click the other workbook's tab and then the cell; the file has to have been saved, as the formula names
it. While both are open the values follow, rows and columns put in or taken out of the source are followed (and Undo there
takes that back), and so is renaming its sheet. A workbook keeps the values of just the cells it reads, so it shows them
when the other file is not open. Opening a workbook never reads other files; **Data > Update Links** reads them again,
and a formula you type that names a closed file reads it then. A closed file is looked for where it was, then beside the
workbook that reads it. Excel and LibreOffice links are read and written in `.xlsx` and `.ods`. Not yet: named ranges of
another workbook, and `INDIRECT` across workbooks.

**Format > Sheet > Move or Copy Sheet** moves or copies the sheet shown, within its workbook, into another open one, or into a new
one. Its cells, formatting, sizes, merged cells, notes, rules, filter, print settings and charts of its own data go with it;
macros stay. Across workbooks, what a formula read on a sheet that stayed becomes a link back (or the value, if the file
was never saved), and after a move, formulas left behind link to where the sheet went (or show `#REF!` if that workbook
was never saved). Left out, and said when it happens: charts and rules that read another sheet; pivot tables of data that
stayed become ordinary cells. A move is undone in two steps, once in each workbook. Other open workbooks that already
linked to a moved sheet are not pointed at its new place.

Cells copied or cut in one tab paste into another with their formulas, fonts, fills, borders and number formats. A formula
reads the same places relative to its new cell; what it reads on another sheet of the workbook it came from becomes a
link back to that file (or, if that was never saved, the cell gets the value). A range name the other sheet lacks comes
with its cells, or is written out as a link. Column widths do not come along. Each workbook has its own Undo for its half.

A cut is a move, to another sheet as much as on one: formulas that named the cells follow them, a cut formula goes on
reading what it read, and names, tables and rules inside the block go too. Cut to another workbook, both sides are linked,
which needs the destination to have been saved. Workbooks other than these two that link to the cells are not redirected.

Any paste, within a sheet or between tabs, also brings merged areas, conditional formats, validation rules and notes.
Paste Special brings merged areas and conditional formats with Formats, all four with All, and none with Values or
Formulas.

## Tables

Excel tables in an `.xlsx` file are kept, and formulas can name their columns: `Sales[Amount]`, `[@Qty]` for the same row,
`Sales[[#Totals];[Amount]]`, and `#All`, `#Data` and `#Headers`. A table grows and shrinks with rows and columns inserted or
deleted inside it, and renaming a header cell renames the column in the formulas. `.ods` files do not keep tables: the
formulas are saved with the cells they mean.

Insert > Table (Ctrl+T) makes a table of the selection, or of the block of data around the cursor; if the first row does not
hold the column names, a row of them is put in above. A table is shaded by its style and has filter buttons on its header
row (Data > Filter > AutoFilter, with the cursor in the table, takes them away and brings them back). Typing just below a table
without a totals row adds the row to it, carrying down the formatting and any column that is a formula in every row.
Typing just right of a table, in a column with nothing in the table's rows, adds a column.

Data > Table Settings, with the cursor in a table, renames it (formulas follow), chooses its style and banding, adds or
removes a totals row, or converts it to plain cells (formulas then name the cells, and the colours stay).

A filter button, on a table or an AutoFilter, lists the column's values; "(Choose several...)" ticks any number of them.
While a filter hides rows, copying, pasting, Delete, formatting, Fill Down and the sum in the status bar take the shown
rows only, and Find and Replace pass over the others; cutting moves them all. Charts leave hidden rows out, and AutoSum under a filtered list writes SUBTOTAL.

## Functions

The function helper lists them all with their arguments. Beyond the everyday ones there are the lookup functions (`XLOOKUP`,
`VLOOKUP`, `INDEX`/`MATCH`, `OFFSET`, `INDIRECT`, `ADDRESS`, `GETPIVOTDATA`), the `...IFS` family with `IFS` and `SWITCH`, `TEXTJOIN`,
`CONCAT`, `TEXT` and `VALUE`, ranks and percentiles, dates (`EDATE`, `EOMONTH`, `NETWORKDAYS`, `WORKDAY`, `DATEDIF`,
`YEARFRAC`) and money (`PMT`, `PV`, `FV`, `RATE`, `NPV`, `IRR`, `XNPV`, `XIRR`). They give what Excel and LibreOffice give and
are saved under the names both know. Also `AVERAGEIF`, `LOOKUP`, `XMATCH`, `TEXTBEFORE`/`TEXTAFTER`, `FIXED`, `DOLLAR`,
`HYPERLINK` (shows its text), the statistics of a fitted line (`SLOPE`, `INTERCEPT`, `CORREL`, `RSQ`, `FORECAST`), other means
and spreads, `COMBIN`, the hyperbolic functions and more depreciation and loan figures. Dates written 2026-03-01 are read by
`DATEVALUE`. Also the t and chi-square distributions and their tests, `TREND`, `LINEST` and `GROWTH`, bond and bill figures
(`PRICE`, `YIELD`, `DURATION`, `ACCRINT` ...), `CONVERT`, the base converters, and `LET`. `FILTER`, `SORT`, `UNIQUE`,
`SEQUENCE`, `TEXTSPLIT` and the like, typed into a cell, spill: the result fills as many cells below and to the right as it
needs, grows and shrinks with its data, and shows `#SPILL!` when something is in the way. View > Spill Array Results turns
that off, so that only the first value shows. Dynamic arrays in `.xlsx` files are read and written as such.

## Array formulas

Ctrl+Shift+Enter enters what is typed as an array formula: ranges are taken cell by cell, so `=SUM(A2:A9*B2:B9)` adds up the
products and `=MAX(IF(C2:C9="x";B2:B9))` picks among the rows that match. With several cells selected the result fills them.
The formula bar shows it in braces. A block is changed as a whole, from any of its cells, again with Ctrl+Shift+Enter. They
are read from and written to `.xlsx` and `.ods` as array formulas. Lists can be written in the formula
itself: `{1,2;3,4}`.

## Printing and zoom

File > Print > Print... (Ctrl+P) prints through CUPS or saves a PDF. File > Print > Print Preview..., or Preview in the Print window, shows the
pages as they will come out. View sets the zoom: fixed steps, Custom Zoom... (25 to 400%), or Ctrl and the mouse wheel.

File > Print > Set Print Area makes printing the sheet print only the selected cells, and Repeat Selected Rows (or Columns) on Each
Page puts headings on the following pages; Clear Print Area and Stop Repeating undo them. They are the sheet's own, the same
ones Excel has: read from and written to Excel files, and they move with inserted or deleted rows and columns. Printing with
*Selection* chosen prints the selection whatever the print area says.

Each sheet keeps its own page setup: paper, direction, margins, scale or fit to pages, centring, grid lines, header and
footer. It is read from and written to `.xlsx` and `.ods`, and macros can set it through `PageSetup`. In a header or footer
`&L`, `&C` and `&R` start the left, centre and right parts, and `&P`, `&N`, `&D`, `&T`, `&F` and `&A` stand for the page
number, number of pages, date, time, file and sheet. Manual page breaks are not kept yet, and first and even page headers are
kept in `.xlsx` but not printed.

## Split panes

View > Split Panes, or Remove the Split, divides the view above and to the left of the current cell into panes that scroll
apart. Drag a divider to move it; double-click it, or drag it to the headings, to remove it. The wheel scrolls the pane under
the mouse and the scroll bars move the pane last clicked in. A sheet is either split or has frozen rows and columns, not both.
The split is saved in .xlsx and .ods.

## LAMBDA, spilled blocks and forecasting

LAMBDA makes a function of your own, typed in a formula or given a name with Insert > Names, and MAP, REDUCE, SCAN, BYROW,
BYCOL and MAKEARRAY apply one over a block. `A1#` is the whole block spilled from A1, and a range can run from one INDEX to
another. FORECAST.ETS and its companions forecast a series with a trend and a season. Excel does not publish how it fits
that model, so these forecasts are close to Excel's (typically within a few percent) but not the same.

## Opening CSV and other text files

A window shows the start of the file as it will come in, and lets you choose the separator, text quote, encoding, decimal
mark and first line, and for each column whether it is General, Text (007 keeps its zeros), Number, a date in a given
order, or left out. Its tick box turns it off for later files; File > Import Text File always shows it.

Save writes the file back the way it came: its separator, quote character, decimal mark, encoding and line endings, with
dates as dates. If lines or columns were left out on import it opens as a new workbook, so the file is not written over. Saving a text file warns, once for each file, when formulas would become their results
or other sheets would be left out.

## Export JSON

File > Export JSON writes the sheet, or the selected cells, as an array with one object for each row, holding values and not
formulas. The properties are named from the column headings, or by the column letters when there are none. Numbers and
TRUE/FALSE stay as such, dates and times are written as `2026-12-25` and `13:30:00`, and empty cells and errors are `null`.
Empty rows and rows hidden by a filter are left out.

## Inserting and deleting

Insert and Delete work on whole rows and columns, on sheets, and on a block of cells: *Cells, Shifting Down/Right* and
*Cells, Shifting Up/Left* move only the cells below or beside the selection. Formulas follow. It is refused, with the reason,
where it would cut through a merged cell, a filtered list, a pivot table or a query.

## Hidden sheets

Format > Sheet > Hide Sheet takes a sheet's tab away and Format > Sheet > Unhide Sheet... brings it back; the state is saved in .xlsx and .ods.
Find and Replace pass hidden sheets by. A sheet that an Excel macro hid "very hidden" stays out of the Unhide list, as in Excel.

## Narrow columns

A number or date is never shown cut off, where the part left could read as another value. A plain number is rounded or
written with a power of ten to fit; a date or a formatted number shows `####` until the column is wide enough. Typing a
date into a column of the standard width widens it.

## Goal Seek, arrows that trace precedents and dependents and Subtotals

**Data > What-If > Goal Seek...** changes one cell until a formula gives the value you want: the loan amount that makes the payment
500, say. **Data > Group and Outline > Subtotals...** puts a line of totals after each run of equal entries in a column (sort by it first),
with a grand total at the end, grouped so that the detail folds away. *Remove All* in the same window takes them out.

## Flash Fill

Type one or two examples in a column beside your data (a first name next to each full name, say) and choose
**Data > Data Tools > Flash Fill** (Ctrl+E). The empty cells of the column are made the same way: from words, initials, digits or the
first or last letters of the other columns, joined with whatever fixed text the examples have. It finds simple patterns
only; check what it filled, and Undo takes it back.

## Text formatted in parts

A cell of an Excel file with one word in bold, or in another colour, is shown that way (on one line: a wrapped cell is
shown plain), and saved back to `.xlsx` with its parts as long as the text is not changed. It cannot be made in mkcalc.

## Form controls

Insert > Controls > Form Control puts check boxes, option buttons, drop-down and list boxes, spin buttons, scroll bars, group boxes, labels
and buttons on a sheet. A control writes its **linked cell** and shows what that cell holds, so formulas can use it: a check
box writes TRUE or FALSE, a group of option buttons the number of the one chosen, a list the number of its entry. Option
buttons inside a group box form a group of their own. A control can also run a macro. Click a control to use it;
right-click selects it, to drag or resize it, press Enter to change its settings, or Delete to remove it. A scroll bar is
moved with its arrows and by clicking the bar, not by dragging the slider. Controls are kept in Excel files (not `.ods`)
and are not printed.

## Passwords

A password-protected `.xlsx` or `.xlsm` file asks for its password when it is opened, and is saved protected again.
**File > Password...** sets, changes or removes it. Files are encrypted the way current Excel does it (AES-256); the older
Excel 2007 protection is read as well. Recovery copies of a protected workbook are protected too. Saving as `.ods`, `.csv`
or text drops the protection, after asking. A forgotten password cannot be recovered.

## Sparklines

**Insert > Sparklines > Sparklines...** draws a tiny chart inside a cell for each row (or column) of a block of numbers: a line,
columns, or gain or loss, with the highest and lowest marked if wanted. They follow the figures, move with inserted and
deleted rows, and are kept in `.xlsx` and `.ods` files.

## Spelling

**Data > Data Tools > Spelling...** (F7) goes through the text of the selection, or of the whole sheet when one cell is selected, and
asks about each word that is not in the dictionary: change it (once or everywhere), ignore it, or add it to your own
words. It uses the hunspell library and dictionary of the system (the packages `libhunspell-1.7-0` and
`hunspell-en-us`, or the dictionary of your language).

## Data tables

A data table shows what a formula gives for many inputs at once. Put the values down the left of a block and the formulas
along its top (or both sets of values, with one formula in the corner), select the block, and use **Data > What-If > Data
Table...**: give the cell each set of values goes into. The answers follow when anything changes. To remove a table,
select all its answers and press Delete. Tables made in Excel work, and are saved in `.xlsx` files as Excel's own; `.ods`
keeps only the answers.

## Scenarios

A scenario is a named set of values for up to 32 cells, such as a best and a worst case. Select the cells, use
**Data > What-If > Scenarios...**, type a name and press *Add*; *Show* puts a scenario's values back into its cells. They are Excel's
own scenarios in `.xlsx` files; `.ods` does not keep them.

## Consolidate

**Data > Consolidate...** brings several blocks, from any sheets, together at the cursor: their sum, count, average,
largest, smallest or product. The blocks are matched cell by cell, or by the labels of the top row and left column, which
may then be in a different order in each. The result is plain numbers; run it again after the figures change.

## Pivot tables

Put the cursor in a block of data with a row of headings and choose **Insert > Pivot Table**. Put fields in *Rows*,
*Columns*, *Values* (sum, count, average, smallest or largest) and *Filters*; a preview shows the result. The table goes on
a new sheet or at a cell you name. The lines can be ordered by name or by their total, and lines that total zero can be
left out (both go by the first value).

*Filter...* under *Rows* and *Columns* keeps only some items of the picked field: by their labels (equals, begins with,
contains, between and so on), or by what they total (greater than, between, the largest or smallest so many). A value
filter on an inner field judges its items within each outer item, and the grand total is that of what is shown.

A field of dates in *Rows* or *Columns* can be grouped with the **Group** box: by years, quarters, months, or years with
quarters or months under them. Months alone put the January of every year together. The same box
groups dates into spans of so many days (7 for weeks, counted from the first date), and numbers into ranges of a width you
give (a number on the line between two ranges goes into the higher). The grouping is kept in .ods and
.xlsx and Excel shows it; LibreOffice shows the figures but drops the grouping, so refreshing there lists every date. It is made of ordinary cells, so formulas and charts can use them.

**Calculated field...** makes a value out of the totals of other columns, such as `Qty*'Unit Price'` or `Sales-Cost` (a
name with spaces goes in quotes). The formula works on the totals of each line, not row by row, as in Excel. Pick the field
among the fields and press the button again to change it; an empty formula removes it. Excel files keep calculated fields;
a table that uses one is saved to `.ods` as plain cells.

*Show value* turns a value into its share of the grand total, of its row's total or of its column's total.

After the data changes, use **Data > Pivot Table > Refresh Pivot Table**. Rows added directly below the data are taken in, up to the
first empty row or a line of totals, and you are told how many. Added columns are not (open the table again and widen
*Data*). *Pivot Table...* with the cursor in a table edits it.

Pivot tables are saved in `.ods` and `.xlsx` files. Excel builds the table again, in its own layout, when it opens a file
mkcalc saved. Pivot tables from Excel files can be refreshed and edited. One that uses something mkcalc does not have
(calculated items, outside data, hand-made groups) stays as plain cells, and the message
on opening says why; it cannot be refreshed here, but saving as `.xlsx` writes it back for Excel.

## Slicers

With the cursor in a table or a pivot table, **Insert > Controls > Slicer...** makes a panel of the items of the columns you tick.
Click an item to show only that one; hold Ctrl, or press the ticked-lines button at the top, to add and remove items
one at a time; the funnel button shows everything again. Take hold of a slicer by its caption to move it (or right-click
it to select it), and press Delete to remove it, which also shows again what it had left out. Excel files keep slicers,
including ones made in Excel. A slicer shared by several pivot tables is not read, timelines are not shown yet, and `.ods`
files do not keep slicers.

## Named ranges

A name (typed in the cell address box, or Insert > Names..., Ctrl+F3) stands for its cells in formulas anywhere in the
workbook; a sheet with its own range of the same name uses that one. Kept in ODS and XLSX.

Names in an Excel file that stand for a constant or a calculation (`TaxRate` for 0.07, or a range that sizes itself with
`OFFSET` and `COUNTA`) work in formulas and move with inserted and deleted rows. Make your own in the same window by
writing `=` and a constant or formula under *Refers to*. Saved in ODS and XLSX. One from a file that reads cells relative
to the cell using it is only carried.

## Conditional formatting

Format > Conditional Formatting... changes how cells look: by what they hold (equals, greater, between, contains, empty...),
by how they stand in the range (the highest or lowest, above or below the average, also by one to three standard deviations,
duplicates, values there only once), by when a date falls (yesterday, last week, this month...), by a formula written for
the first cell of the range (=$B2>100), or, for numbers, as a colour scale, data bars or a set of three to five icons
(17 sets: arrows, traffic lights, marks, flags, ratings, quarters). Screen and print show them. Saved in ODS and XLSX.
Thresholds of their own on a scale, bar or icon set from a file are used and kept (they cannot be edited here). In ODS a
standard deviation rule is saved as the formula that means the same.

## Validation

Data > Validation... limits what a cell takes: a whole or decimal number, a date (written 2026-12-31), a time (14:30), a
list, a text length, or a formula of your own (`=A1>B1`, written for the first cell of the range). A limit may be a formula
too (`=B1`, `=TODAY()`), and a list may come from another sheet (`=Sheet2.A1:A9`) or a named range (`=fruit`). It can show
a message beside the cell while it is selected, also without any limit (Any value), and has its own message for an entry
that is refused. Saved in ODS and XLSX.

Opening an XLSX file says what it holds that mkcalc does not keep or cannot use, so that the original is not saved over
without knowing. Text rotation, shrink to fit, pattern and gradient fills, diagonal borders, double underlines, superscripts and the
file's title and author are not shown but are saved back. Comments (as cell notes), hidden rows and columns, and AutoFilter choices (one or several values, or
one comparison) are kept. Links, pictures, shapes, and names that are not cells are neither shown nor usable here, but are held while the file
is open and written back when you save as XLSX (they move with rows and columns); saving as another format asks first.
Macros are
never run on their own; they are kept and written back when you save as `.xlsm` (form controls are kept in any Excel file; ActiveX controls and user forms are not),
and can be run with Helpers > Run Macro (see *Macros* below). See *Pivot tables* above for those.

In formulas `DATE` takes the full year and `YEAR` gives it, as in Excel and LibreOffice.

## Macros

Helpers > Run Macro... (Alt+F8) lists the macros of an `.xlsm` workbook that can be started by hand, shows what each one
does, and runs the one you choose. Nothing runs when a file is opened. One Undo takes a whole run back, and a macro that
runs on has a Stop button. This is a first version of a VBA interpreter, so expect macros that it cannot run yet; it says
which line stopped it and why.

* The language: variables and arrays, `If`, `Select Case`, the loops, `With`, `Sub` and `Function`, `On Error`, the usual
  text, number and date functions, `Collection`, `Scripting.Dictionary` and `VBScript.RegExp`, `MsgBox` and `InputBox`,
  user types, `Enum` and class modules with properties.
* The workbook: `Range`, `Cells`, `Rows`, `Columns`, `Selection`, `ActiveCell`, values and formulas (also R1C1), `Offset`,
  `Resize`, `End`, inserting and deleting rows, columns and blocks of cells, copy, paste, fill, sort, filter, remove duplicates, text to columns, find and replace, number
  formats, fonts, fills, borders, alignment, widths, merged and hidden cells, sheets (add, copy, move, delete),
  comments, range names, print area and titles, conditional formats, validation, and `WorksheetFunction`.
* Also tables (`ListObjects`), charts (`ChartObjects`, `Shapes.AddChart2`), pivot tables (`PivotCaches`, `PivotFields`,
  `AddDataField`, `RefreshAll`), hyperlinks, sheet protection, tab colours, grouping, array formulas and
  `Application.Run`.
* A macro is given no files, no other programs and no network. It cannot save the workbook. It can read the workbook's
  own path and your user name (`ThisWorkbook.Path`, `Application.UserName`).
* A button on a sheet of an `.xlsm` file is shown, and a click runs its macro. Right-click selects it, to move or delete
  it. Buttons are kept in `.xlsx` and `.xlsm` files, not in `.ods`.
Macros that run by themselves (`Workbook_Open`, `Auto_Open`, `Workbook_BeforeSave`, `Workbook_BeforeClose`, `Auto_Close`,
and on a sheet `Change`, `SelectionChange` and `Activate`) run only after you say so: a workbook that has them asks once when it
is opened, and "Don't Run" is the answer unless you choose otherwise. As in Excel, when one of them changes something the Undo
list is emptied. A change made by a macro does not start another event, and the variables of a module start afresh each time.

* Not yet: user forms, other controls (check boxes, lists), formulas that read another workbook. Page settings other than the
  print area and titles are left to the Print window.

## Pictures

**Insert > Picture...** puts a PNG or JPEG file on the sheet. Drag it to move it or by its corners to size it; Delete
removes it, and Copy, Cut, Paste and Undo work on it. Pictures of Excel files are shown the same way. They are kept in
`.xlsx` files, not yet in `.ods`.

## Charts

Insert > Chart... makes a chart from a block of cells: column, bar, line, area, pie, scatter, column and line, doughnut,
radar, bubble or stock. It floats on the sheet, follows its
cells, prints, and is saved in ODS and XLSX. Each series can have its own colour, a trend line or a right-hand axis, and
charts can be copied and pasted; pasted into another workbook a chart takes a copy of its figures along, on a sheet
named Chart Data. See docs/CHARTS.md.

## Not there yet

See docs/PLAN.md.
