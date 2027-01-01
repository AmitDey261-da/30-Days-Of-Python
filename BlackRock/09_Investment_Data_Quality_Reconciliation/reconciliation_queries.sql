-- Reconciliation break summary (SQL Server style, SELECT only)
SELECT status, COUNT(*) AS breaks, SUM(ABS(value_a - value_b)) AS break_value
FROM (
  SELECT a.market_value AS value_a, b.market_value AS value_b,
         CASE WHEN a.security_id IS NULL THEN 'Missing in A'
              WHEN b.security_id IS NULL THEN 'Missing in B'
              WHEN ABS(a.market_value - b.market_value) > 0.01 THEN 'Value mismatch'
              ELSE 'OK' END AS status
  FROM holdings_a a
  FULL OUTER JOIN holdings_b b
    ON a.portfolio_id=b.portfolio_id AND a.security_id=b.security_id
   AND a.as_of_date=b.as_of_date
) x
WHERE status <> 'OK'
GROUP BY status;
