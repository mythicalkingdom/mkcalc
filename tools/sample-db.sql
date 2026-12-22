-- Made-up data to try mkcalc's database queries on PostgreSQL.  Load with:
--   psql -h localhost -U <user> -d <database> -f sample-db.sql
-- It replaces the schema "sample" and nothing else.
SET client_min_messages = warning;
DROP SCHEMA IF EXISTS sample CASCADE;
CREATE SCHEMA sample;

CREATE TABLE sample.customers (
  id int PRIMARY KEY, name text NOT NULL, region text NOT NULL, since date NOT NULL);
INSERT INTO sample.customers
SELECT i,
       (ARRAY['Alder','Birch','Cedar','Dogwood','Elm','Fir','Ginkgo','Hazel','Ironwood','Juniper'])[1 + (i - 1) % 10]
         || ' ' || (ARRAY['Supply','Works','Trading','Studio'])[1 + (i - 1) / 10],
       (ARRAY['north','south','east','west'])[1 + (i * 7) % 4],
       date '2019-01-15' + (i * 53)
FROM generate_series(1, 40) i;

CREATE TABLE sample.products (
  id int PRIMARY KEY, name text NOT NULL, category text NOT NULL, price numeric(8,2) NOT NULL);
INSERT INTO sample.products VALUES
  (1,'Notebook','paper',3.50), (2,'Sketch pad','paper',7.25), (3,'Envelopes','paper',4.10),
  (4,'Ball pen','writing',1.20), (5,'Fountain pen','writing',24.00), (6,'Pencil set','writing',6.75),
  (7,'Desk lamp','office',32.90), (8,'Stapler','office',8.40), (9,'Shelf','office',54.00),
  (10,'Tape','office',2.15);

CREATE TABLE sample.orders (
  id int PRIMARY KEY, customer_id int NOT NULL REFERENCES sample.customers,
  ordered date NOT NULL, paid boolean NOT NULL, note text);
INSERT INTO sample.orders
SELECT i, 1 + (i * 13) % 40, date '2026-01-01' + (i * 17) % 350, i % 5 <> 0,
       CASE WHEN i % 23 = 0 THEN 'deliver to side door' END
FROM generate_series(1, 400) i;

CREATE TABLE sample.order_items (
  order_id int NOT NULL REFERENCES sample.orders, line int NOT NULL,
  product_id int NOT NULL REFERENCES sample.products, quantity int NOT NULL,
  PRIMARY KEY (order_id, line));
INSERT INTO sample.order_items
SELECT o, l, 1 + (o * 3 + l * 7) % 10, 1 + (o + l * 5) % 12
FROM generate_series(1, 400) o, generate_series(1, 3) l
WHERE l = 1 OR (o + l) % 3 <> 0;

-- more rows than mkcalc takes, to see the limit
CREATE TABLE sample.readings (id int PRIMARY KEY, taken timestamp NOT NULL, value numeric(6,2) NOT NULL);
INSERT INTO sample.readings
SELECT i, timestamp '2026-06-01' + i * interval '10 minutes', round((20 + 5 * sin(i / 23.0))::numeric, 2)
FROM generate_series(1, 6000) i;
