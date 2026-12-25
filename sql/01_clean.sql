-- One row per product line. Returns (cancelled invoices) stay in, with negative quantity.
DROP TABLE IF EXISTS sales;
CREATE TABLE sales AS
SELECT invoice,
       UPPER(TRIM(stock_code))                      AS stock_code,
       TRIM(description)                            AS description,
       quantity,
       price,
       ROUND(quantity * price, 2)                   AS revenue,
       invoice_date,
       DATE(invoice_date, 'start of month')         AS month,
       customer_id,
       country,
       CASE WHEN invoice LIKE 'C%' THEN 1 ELSE 0 END AS is_return
FROM raw
WHERE price > 0
  AND (invoice LIKE 'C%' OR quantity > 0)
  -- the two source sheets overlap from 1 to 9 December 2010
  AND NOT (sheet = 1 AND invoice_date >= '2010-12-01')
  -- keep products, drop postage, fees, manual adjustments, vouchers and tests
  AND (stock_code GLOB '[0-9][0-9][0-9][0-9][0-9]*'
       OR UPPER(stock_code) GLOB 'DCGS[0-9S]*');
CREATE INDEX ix_sales_customer ON sales(customer_id, invoice_date);
