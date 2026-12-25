-- name: monthly_kpis
WITH m AS (
  SELECT month,
         SUM(revenue)                                         AS net_revenue,
         -SUM(CASE WHEN is_return = 1 THEN revenue ELSE 0 END) AS returns_value,
         COUNT(DISTINCT CASE WHEN is_return = 0 THEN invoice END)     AS orders,
         COUNT(DISTINCT CASE WHEN is_return = 0 THEN customer_id END) AS customers
  FROM sales GROUP BY month)
SELECT month,
       ROUND(net_revenue, 2)   AS net_revenue,
       ROUND(returns_value, 2) AS returns_value,
       orders, customers,
       ROUND(net_revenue / orders, 2) AS avg_order_value,
       ROUND(100.0 * (net_revenue / LAG(net_revenue, 12) OVER (ORDER BY month) - 1), 1) AS yoy_growth_pct
FROM m ORDER BY month;

-- name: cohort_retention
WITH orders AS (
  SELECT DISTINCT customer_id, month FROM sales WHERE is_return = 0 AND customer_id IS NOT NULL),
first AS (
  SELECT customer_id, MIN(month) AS cohort FROM orders GROUP BY customer_id),
activity AS (
  SELECT f.cohort,
         (CAST(STRFTIME('%Y', o.month) AS INT) - CAST(STRFTIME('%Y', f.cohort) AS INT)) * 12
         + CAST(STRFTIME('%m', o.month) AS INT) - CAST(STRFTIME('%m', f.cohort) AS INT) AS months_since,
         COUNT(*) AS active
  FROM orders o JOIN first f USING (customer_id)
  GROUP BY f.cohort, months_since)
SELECT cohort, months_since, active,
       ROUND(100.0 * active / FIRST_VALUE(active) OVER (PARTITION BY cohort ORDER BY months_since), 1) AS retention_pct
FROM activity
-- December 2009 is the first month of data, so its "new" customers include existing ones.
-- December 2011 is incomplete.
WHERE cohort > '2009-12-01' AND DATE(cohort, '+' || months_since || ' months') < '2011-12-01'
ORDER BY cohort, months_since;

-- name: customers
WITH c AS (
  SELECT customer_id,
         CAST(JULIANDAY('2011-12-10') - JULIANDAY(MAX(DATE(invoice_date))) AS INT) AS recency_days,
         COUNT(DISTINCT invoice) AS orders
  FROM sales WHERE is_return = 0 AND customer_id IS NOT NULL GROUP BY customer_id),
value AS (
  SELECT customer_id, SUM(revenue) AS net_revenue FROM sales WHERE customer_id IS NOT NULL GROUP BY customer_id),
scored AS (
  SELECT c.*, v.net_revenue,
         NTILE(5) OVER (ORDER BY recency_days DESC, c.customer_id) AS r,
         NTILE(5) OVER (ORDER BY orders, c.customer_id)            AS f,
         NTILE(5) OVER (ORDER BY v.net_revenue, c.customer_id)     AS m
  FROM c JOIN value v USING (customer_id))
SELECT customer_id, recency_days, orders, ROUND(net_revenue, 2) AS net_revenue,
       CASE WHEN recency_days > 90 THEN 'Churned' ELSE 'Active' END AS status,
       CASE WHEN r >= 4 AND f >= 4 THEN 'Champions'
            WHEN r >= 3 AND f >= 3 THEN 'Loyal'
            WHEN r >= 4             THEN 'New or occasional'
            WHEN r <= 2 AND (f >= 4 OR m >= 4) THEN 'At risk, high value'
            WHEN r <= 2             THEN 'Lapsed'
            ELSE 'Needs attention' END AS segment
FROM scored ORDER BY net_revenue DESC;

-- name: segments
WITH c AS (SELECT * FROM customers)
SELECT segment, COUNT(*) AS customers,
       ROUND(SUM(net_revenue), 2) AS net_revenue,
       ROUND(100.0 * SUM(net_revenue) / SUM(SUM(net_revenue)) OVER (), 1) AS revenue_share_pct,
       ROUND(AVG(recency_days), 0) AS avg_recency_days,
       ROUND(AVG(orders), 1) AS avg_orders
FROM c GROUP BY segment ORDER BY net_revenue DESC;

-- name: products
SELECT stock_code, MAX(description) AS product,
       ROUND(SUM(revenue), 2) AS net_revenue,
       SUM(quantity) AS net_units,
       ROUND(-100.0 * SUM(CASE WHEN is_return = 1 THEN revenue ELSE 0 END)
             / NULLIF(SUM(CASE WHEN is_return = 0 THEN revenue ELSE 0 END), 0), 1) AS return_rate_pct
FROM sales GROUP BY stock_code ORDER BY net_revenue DESC;

-- name: countries
SELECT country, ROUND(SUM(revenue), 2) AS net_revenue,
       COUNT(DISTINCT customer_id) AS customers,
       ROUND(100.0 * SUM(revenue) / SUM(SUM(revenue)) OVER (), 1) AS revenue_share_pct
FROM sales GROUP BY country ORDER BY net_revenue DESC;
