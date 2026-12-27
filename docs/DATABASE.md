# Database queries

A query fills a block of cells from a database, with a header row. PostgreSQL and MariaDB servers and SQLite files work (MySQL servers should too, but are not tested).

## Set up

1. Data > Database > Database Connections...: give the connection a name (for example `sales`) and its type. For a server fill in the
   server (empty for the local socket; with MariaDB `localhost` is the socket too), port (empty for the usual one), database and user; for SQLite choose the file.
   Test tries it.

   The list is one for mkcalc and mkdata: a database set up in either shows in both (`~/.config/mk/connections.ini`; a list
   made before is brought into it). A workbook's query finds its connection by name, so renaming or removing one, in either
   program, leaves queries that used the name without it.
2. Put the cursor where the result is to start, Data > Database > Database Query..., write the SQL, Preview, OK.

Data > Database > Refresh Query runs it again; Refresh All Queries runs every query of the workbook; Edit Query changes it; Remove
Query forgets it and leaves the cells. A refresh is one Undo step.

## Passwords

A server's password is asked for when the server wants one. It is kept in the desktop's keyring, or only until mkcalc
is closed ("Ask each time"), and belongs to that user, server and database, so it is not offered to any other. mkdata uses the same one. It is
never written to the workbook or to mkcalc's settings. A password in `~/.pgpass` is used too (PostgreSQL). Without a keyring (as on
Windows for now) it is kept only until mkcalc is closed.

Use a database user that can only read: that protects the data whatever a query says.

## Finding tables and columns

The Tables button in the query window lists the tables and views your login can read; open one to see its columns and
their types. Type in Find to show only what has that text in its name.

Double-click a name (or press Enter on it) to put it into the SQL where the cursor is, written as that database needs it:
with its schema or quotes when necessary. Double-clicking a table while the SQL is empty writes `select * from` it.

## Building a query

The Build button in the query window writes the SQL from choices:

1. Choose the table to start with.
2. Add related tables from the list; it is made from the database's foreign keys. Join by hand... joins on any two columns.
   Keep rows without a match keeps the rows of the earlier table when the joined one has nothing for them.
3. Tick the columns to show. Up and Down set their order, which is also the order of sorting.
4. A column can be sorted, or be a total (sum, count, average, smallest, largest); the other columns then make the groups.
   Count rows adds how many rows are in each group.
5. Add filters: a column, a comparison and a fixed value or a cell. Skip if cell empty switches the filter off then.

### Combining queries (union)

Combine with another adds a further query whose rows go under those of the first: customers and suppliers in one list, say,
or this year's table and last year's. Build each one the same way, with its own tables, joins and filters; the box beside the
button moves between them, and Remove query drops the one on show.

- Columns go by position, not by name. Every query must show as many as the first, in the order wanted (Count rows counts
  as the last one). The first query names them.
- What stands under what must be of a kind: a number under a number, text under text. SQLite does not mind.
- The sorting of the first query sorts the whole result; sorting set in the others is not used.
- Rows that are the same are shown once. Tick "keep rows that are the same" to have all of them (`union all`), for example
  when the rows are to be added up.

Use this SQL puts the result into the query window. The builder writes SQL but never reads it. Instead, its choices are
saved in the workbook with the query, so Build opens them again, also after closing the file. Once the SQL is changed by
hand, Build is greyed out: the builder would not know about the change. Back to built SQL drops the hand edits (it asks
first); undoing them in the SQL box does the same. SQL that never came from the builder has to be cleared before Build can
be used. Calculated columns, such as quantity times price, are such hand edits. The choices are saved in ODS files only,
like the query itself. If a table or column they name is gone, the builder says so and offers to start afresh.

## Values from cells

Write `:name` in the SQL and say which cell supplies it (`B1`, `Sheet2!B1`, a range name of one cell, or `NULL`). The value
is sent apart from the SQL, never pasted into it. An empty cell stops the query unless "Empty cell means NULL" is ticked.
`column = NULL` matches nothing in SQL; for an optional filter write `(:region IS NULL OR region = :region)` (but see PostgreSQL below).

## Formulas over a result

Every column of a result gets a range name made of the query's name and the column's heading: the column `amount` of the
query `orders` is `orders_amount`. A refresh makes the name cover as many rows as there are now, so
`=SUM(orders_amount)` stays right. The names are listed in the hint on the result's first cell.

* Give the query and its computed columns names that read well (`sum(x) AS total`).
* A name works in formulas on the sheet the result is on, not on other sheets.
* Renaming a query or a column renames the range name; formulas that used the old one have to be changed.
* Remove Query keeps the cells and their names.
* A name you defined yourself is never taken over; the column's name gets a number behind it instead.

## Limits and safety

* Only one statement, and only reading. An SQLite file is opened read-only; on a server the statement runs in a
  read-only transaction that is rolled back.
* 5,000 rows. When there are more you are asked whether to fill the first 5,000.
* What a database returns is never taken as a formula.
* Dates and times arrive as spreadsheet dates. A number with more than 15 digits stays text so that no digit is lost.
* In PostgreSQL a parameter tested for NULL may need its type said: `(:region::text IS NULL OR region = :region)`.
* The workbook holds the SQL, the connection's name and the results, but no file location or password. Someone else who
  opens it sets up a connection of that name, and is shown the SQL and asked before it runs.
* Results are saved in the file: whoever gets the workbook sees the rows.
* Changes typed into a result are lost on refresh.

A file saved again by LibreOffice keeps the SQL and the connection name but not the parameter cells: choose them again
with Edit Query.

## Trying it

`tools/sample-db.sql` makes a schema `sample` of made-up data (customers, products, orders, their lines, and 6,000
readings to see the row limit). With B1 holding `north`:

    select o.id, c.name as customer, o.ordered, sum(i.quantity * p.price) as total, o.paid
    from sample.orders o
    join sample.customers c on c.id = o.customer_id
    join sample.order_items i on i.order_id = o.id
    join sample.products p on p.id = i.product_id
    where c.region = :region
    group by o.id, c.name
    order by o.id

For MariaDB, `tools/sample-db-mysql.sql` makes the same data in tables named `sample_customers`, `sample_orders` and so
on. The query above works with those names in place of `sample.customers` and the rest.

## MariaDB and MySQL

* Only `SELECT`, `WITH`, `VALUES` and `SHOW` are sent, never `INTO OUTFILE` or `/*! */` comments.
* A column of `BOOLEAN` (`TINYINT(1)`) shows TRUE or FALSE.
