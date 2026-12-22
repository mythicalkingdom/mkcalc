# Database queries

A query fills a block of cells from a database, with a header row. SQLite files work in this version.

## Set up

1. Data > Database Connections...: give the connection a name (for example `sales`) and choose the file.
2. Put the cursor where the result is to start, Data > Database Query..., write the SQL, Preview, OK.

Data > Refresh Query runs it again; Refresh All Queries runs every query of the workbook; Edit Query changes it; Remove
Query forgets it and leaves the cells. A refresh is one Undo step.

## Values from cells

Write `:name` in the SQL and say which cell supplies it (`B1`, `Sheet2!B1`, a range name of one cell, or `NULL`). The value
is sent apart from the SQL, never pasted into it. An empty cell stops the query unless "Empty cell means NULL" is ticked.
`column = NULL` matches nothing in SQL; for an optional filter write `(:region IS NULL OR region = :region)`.

## Limits and safety

* Only one statement, and only reading. The file is opened read-only.
* 5,000 rows. When there are more you are asked whether to fill the first 5,000.
* What a database returns is never taken as a formula.
* The workbook holds the SQL, the connection's name and the results, but no file location or password. Someone else who
  opens it sets up a connection of that name, and is shown the SQL and asked before it runs.
* Results are saved in the file: whoever gets the workbook sees the rows.
* Changes typed into a result are lost on refresh.

A file saved again by LibreOffice keeps the SQL and the connection name but not the parameter cells: choose them again
with Edit Query.
