-- BlackRock analytics SQL practice (SQL Server style). SELECT only.
-- Tables assumed: holdings(portfolio_id, security_id, as_of_date, quantity, market_value, sector, country)
--                 prices(security_id, price_date, price)
--                 security_master(security_id, security_name, asset_class, sector, country)

-- 1. Exposure by sector
SELECT sector, SUM(market_value) AS exposure,
       COUNT(*) AS positions
FROM holdings
WHERE as_of_date = '2027-01-01'
GROUP BY sector
ORDER BY exposure DESC;

-- 2. Portfolio weight per holding (window function)
SELECT portfolio_id, security_id, market_value,
       market_value * 100.0 / SUM(market_value) OVER (PARTITION BY portfolio_id) AS weight_pct
FROM holdings WHERE as_of_date = '2027-01-01';

-- 3. Latest record per portfolio
WITH ranked AS (
  SELECT *, ROW_NUMBER() OVER (PARTITION BY portfolio_id ORDER BY as_of_date DESC) AS rn
  FROM holdings)
SELECT * FROM ranked WHERE rn = 1;

-- 4. Holdings missing a price (data quality break)
SELECT h.* FROM holdings h
LEFT JOIN prices p ON p.security_id = h.security_id AND p.price_date = h.as_of_date
WHERE p.price IS NULL;

-- 5. Duplicate business keys
SELECT portfolio_id, security_id, as_of_date, COUNT(*) AS cnt
FROM holdings GROUP BY portfolio_id, security_id, as_of_date
HAVING COUNT(*) > 1;

-- 6. Reconciliation: System A vs System B breaks
SELECT COALESCE(a.portfolio_id, b.portfolio_id) AS portfolio_id,
       COALESCE(a.security_id, b.security_id) AS security_id,
       a.market_value AS value_a, b.market_value AS value_b,
       CASE WHEN a.security_id IS NULL THEN 'Missing in A'
            WHEN b.security_id IS NULL THEN 'Missing in B'
            WHEN ABS(a.market_value - b.market_value) > 0.01 THEN 'Value mismatch'
            ELSE 'OK' END AS status
FROM holdings_a a
FULL OUTER JOIN holdings_b b
  ON a.portfolio_id = b.portfolio_id AND a.security_id = b.security_id
 AND a.as_of_date = b.as_of_date
WHERE a.security_id IS NULL OR b.security_id IS NULL
   OR ABS(a.market_value - b.market_value) > 0.01;

-- 7. Top 5 holdings per portfolio
WITH ranked AS (
  SELECT *, RANK() OVER (PARTITION BY portfolio_id ORDER BY market_value DESC) AS rnk
  FROM holdings WHERE as_of_date = '2027-01-01')
SELECT * FROM ranked WHERE rnk <= 5;

-- 8. Day-over-day market value change (self-join idea via LAG)
SELECT portfolio_id, security_id, as_of_date, market_value,
       market_value - LAG(market_value) OVER (
         PARTITION BY portfolio_id, security_id ORDER BY as_of_date) AS change_value
FROM holdings;
