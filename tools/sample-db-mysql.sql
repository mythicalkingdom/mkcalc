-- Made-up data to try mkcalc's database queries on MariaDB.  Load with:
--   mariadb -h localhost -u <user> -p <database> < sample-db-mysql.sql
-- It replaces the tables whose names start with "sample_" below and nothing else.
DROP TABLE IF EXISTS sample_order_items, sample_orders, sample_products, sample_customers, sample_readings;

CREATE TABLE sample_customers (
  id int PRIMARY KEY, name varchar(60) NOT NULL, region varchar(10) NOT NULL, since date NOT NULL);
INSERT INTO sample_customers
SELECT seq,
       concat(elt(1 + (seq - 1) % 10, 'Alder','Birch','Cedar','Dogwood','Elm','Fir','Ginkgo','Hazel','Ironwood','Juniper'), ' ',
              elt(1 + (seq - 1) DIV 10, 'Supply','Works','Trading','Studio')),
       elt(1 + (seq * 7) % 4, 'north','south','east','west'),
       date '2019-01-15' + INTERVAL seq * 53 DAY
FROM seq_1_to_40;

CREATE TABLE sample_products (
  id int PRIMARY KEY, name varchar(40) NOT NULL, category varchar(20) NOT NULL, price decimal(8,2) NOT NULL);
INSERT INTO sample_products VALUES
  (1,'Notebook','paper',3.50), (2,'Sketch pad','paper',7.25), (3,'Envelopes','paper',4.10),
  (4,'Ball pen','writing',1.20), (5,'Fountain pen','writing',24.00), (6,'Pencil set','writing',6.75),
  (7,'Desk lamp','office',32.90), (8,'Stapler','office',8.40), (9,'Shelf','office',54.00),
  (10,'Tape','office',2.15);

CREATE TABLE sample_orders (
  id int PRIMARY KEY, customer_id int NOT NULL, ordered date NOT NULL, paid boolean NOT NULL, note varchar(80),
  FOREIGN KEY (customer_id) REFERENCES sample_customers (id));
INSERT INTO sample_orders
SELECT seq, 1 + (seq * 13) % 40, date '2026-01-01' + INTERVAL (seq * 17) % 350 DAY, seq % 5 <> 0,
       IF(seq % 23 = 0, 'deliver to side door', NULL)
FROM seq_1_to_400;

CREATE TABLE sample_order_items (
  order_id int NOT NULL, line int NOT NULL, product_id int NOT NULL, quantity int NOT NULL,
  PRIMARY KEY (order_id, line),
  FOREIGN KEY (order_id) REFERENCES sample_orders (id),
  FOREIGN KEY (product_id) REFERENCES sample_products (id));
INSERT INTO sample_order_items
SELECT o.seq, l.seq, 1 + (o.seq * 3 + l.seq * 7) % 10, 1 + (o.seq + l.seq * 5) % 12
FROM seq_1_to_400 o, seq_1_to_3 l
WHERE l.seq = 1 OR (o.seq + l.seq) % 3 <> 0;

-- more rows than mkcalc takes, to see the limit
CREATE TABLE sample_readings (id int PRIMARY KEY, taken datetime NOT NULL, value decimal(6,2) NOT NULL);
INSERT INTO sample_readings
SELECT seq, timestamp '2026-06-01 00:00:00' + INTERVAL seq * 10 MINUTE, round(20 + 5 * sin(seq / 23.0), 2)
FROM seq_1_to_6000;
