# Helper programs

A helper is a small separate program that puts something into the sheet: one value, or a block of values that fills
several cells. It can be written in any language. It talks to mkcalc through its command line, standard input and
standard output, with JSON (UTF-8). The protocol is version 1, the same as in mkwrite and mkpresent, with `value` and
`values` added.

A complete example comes with mkcalc: `tools/helpers/example.py` in the source, installed by the package as
`/usr/share/mkcalc/helpers/example.py` (it needs Python 3). Add this line under `Helpers > Helper Programs...` to try
it, and copy the file to start a helper of your own:

```
/usr/share/mkcalc/helpers/example.py
```

It has three actions: **Time Stamp** (one value), **Times Table** (a block the size of the selection, 10 by 10 from a
single cell) and **Summary of the Selection** (labels and numbers about the selected cells).

## Setting up

`Helpers > Helper Programs...`: one command per line (quote a path with spaces), `Check` asks each program what it
offers, and a key can be given to each action. The actions then appear in the **Helpers** menu. The list is kept in
`~/.config/mkcalc/helpers.txt`.

## The two commands

`<command> describe` prints one JSON object within a few seconds:

```json
{ "protocol": 1, "name": "Example Helper",
  "actions": [ { "id": "now", "label": "Time Stamp", "key": "Ctrl+Alt+T" } ] }
```

`<command> run <action id>` reads one JSON object on standard input and prints one on standard output. It may open a
window of its own; mkcalc waits (up to ten minutes) and takes no input meanwhile.

### The request

```json
{ "protocol": 1, "program": "mkcalc", "action": "summary", "mode": "new",
  "selection": "the selected cells as shown, tabs between columns, one line a row",
  "cells": { "sheet": "Sheet1", "range": "A1:B2", "rows": 2, "columns": 2,
             "values": [ [1, "pear"], [true, null] ] } }
```

Formulas are sent as their results. Above 10,000 selected cells `values` is left out and `selection` is empty.

### The answer

The result is put at the top left cell of the selection. Give one of:

| Answer | Meaning |
|---|---|
| `{"ok": true, "value": 42}` | one cell |
| `{"ok": true, "values": [["a", 1], ["b", 2]]}` | a block, row by row |
| `{"ok": true, "values": [1, 2, 3]}` | a plain list: one column, downwards |

* A number is a number and `true` / `false` are truth values.
* A string is text, also when it looks like a number (`"007"` stays `007`). A string that starts with `=` is a formula
  (OpenFormula, `;` between arguments), placed as written: its references are not shifted.
* `null` or `""` empties the cell. Rows of unequal length are filled out with empty cells.
* `"notice"`: a short line for the status bar.

A block that would replace cells that hold something asks first. One Undo takes the whole result back. Cell formats are
kept.

Cancel: `{"ok": false, "cancelled": true}`. Failure: `{"ok": false, "error": "why"}`; an exit code other than 0 shows
the first line of standard error.

A helper written for mkwrite that answers with `paragraphs` works too: each paragraph becomes one cell, downwards.
