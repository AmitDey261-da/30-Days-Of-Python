# SQL — Questions and Answers

SQL Server base, same logic in most databases.

## Concepts — what / why / when

### JOIN
- **What:** Combine rows from two tables on a key.
- **Why:** Holdings + prices + security master live in separate tables.
- **When:** Every report.
- **Example:** holdings JOIN prices ON security_id.

### GROUP BY / HAVING
- **What:** Summarise rows into groups; HAVING filters groups.
- **Why:** Exposure by sector/country/portfolio.
- **When:** Risk reporting.
- **Example:** SUM(market_value) GROUP BY sector HAVING SUM(...)>0.

### Window functions
- **What:** Calculate across related rows without collapsing them.
- **Why:** Rank, running total, latest record, day change.
- **When:** Latest price, top holdings.
- **Example:** ROW_NUMBER() OVER (PARTITION BY portfolio ORDER BY date DESC).

### CTE
- **What:** Named temporary result with WITH.
- **Why:** Readable multi-step logic.
- **When:** Reconciliation pipelines.
- **Example:** WITH latest AS (...) SELECT ...

### Reconciliation anti-join
- **What:** LEFT JOIN + IS NULL finds rows missing on other side.
- **Why:** Break detection between two systems.
- **When:** Daily DQ checks.
- **Example:** System A holdings missing in System B.


## Interview questions with proper answers

**Q1. INNER vs LEFT JOIN?**

A: INNER keeps only matching rows both sides. LEFT keeps all left rows and matching right rows, NULL where no match. For reconciliation I use LEFT JOIN so missing records are visible, not silently dropped.

**Q2. How do you find duplicates?**

A: GROUP BY the business key HAVING COUNT(*) > 1. Then check if duplicates are true duplicates or valid multiple lots before deleting anything.

**Q3. Latest record per portfolio?**

A: CTE with ROW_NUMBER() OVER (PARTITION BY portfolio_id ORDER BY as_of_date DESC), then WHERE rn = 1.

**Q4. WHERE vs HAVING?**

A: WHERE filters rows before grouping; HAVING filters groups after aggregation, e.g. HAVING SUM(market_value) > 1000000.

**Q5. How do you reconcile two holdings tables?**

A: Full outer join on portfolio + security + date, compare quantity and market value with a tolerance, list breaks: missing in A, missing in B, value mismatch. Investigate root cause, do not force totals to match.

**Q6. What is a window function example for risk?**

A: Rank holdings by market value inside each portfolio: RANK() OVER (PARTITION BY portfolio ORDER BY market_value DESC) to find top exposures.

**Q7. NULL handling?**

A: NULL means unknown, not zero. Use IS NULL to test, COALESCE to replace for display/totals only when business rule says so. COUNT(*) counts rows, COUNT(col) skips NULLs.

**Q8. How do you optimise a slow query?**

A: Check execution plan, filter early, join on indexed keys, avoid functions on indexed columns in WHERE, select only needed columns, avoid SELECT *. Measure before and after.

**Q9. UNION vs UNION ALL?**

A: UNION removes duplicates and sorts, slower. UNION ALL keeps all rows. Use UNION ALL unless deduplication is required.

**Q10. CASE WHEN use?**

A: Bucketing: CASE WHEN market_value >= 10000000 THEN 'Large' WHEN ... END for exposure bands and DQ status flags.

**Q11. Self-join use?**

A: Compare today vs yesterday holdings: join table to itself on security with date = previous date to find quantity/value change.

**Q12. What is a primary key / foreign key?**

A: Primary key uniquely identifies a row. Foreign key links to another table's key and protects referential integrity.

**Q13. DELETE vs TRUNCATE vs DROP?**

A: DELETE removes rows with WHERE and logs; TRUNCATE removes all rows fast, keeps table; DROP removes table structure. Never run on production without approval and backup.

**Q14. How do you check data quality in SQL?**

A: Row counts, NULL counts per column, duplicate keys, orphan foreign keys, value range checks (negative price/quantity), totals reconciliation to source.

**Q15. Explain CTE vs subquery vs temp table.**

A: CTE is readable inline logic for one statement. Subquery is nested. Temp table stores intermediate result for reuse/indexing in a session. Choose readability first, performance second.

**Q16. How calculate portfolio weight in SQL?**

A: market_value / SUM(market_value) OVER (PARTITION BY portfolio) * 100. Window sum gives portfolio total on each row.

**Q17. Date handling for as-of reporting?**

A: Filter as_of_date = report date, never use today's data for a past report. Use DATEADD/DATEDIFF carefully and test month-end.

**Q18. What is indexing, in simple terms?**

A: Like a book index: database finds rows faster without scanning every page. Cost: extra storage and slower inserts/updates.

**Q19. How find holdings with price missing?**

A: LEFT JOIN prices on security and date WHERE price IS NULL. Those positions cannot be valued correctly — flag, do not value at zero silently.

**Q20. Interview SQL task approach?**

A: Clarify tables/keys/output, write step by step, test with small sample, check totals and edge cases (NULL, duplicates), then explain logic in simple words.


## Common mistakes

- Using = NULL instead of IS NULL.
- INNER JOIN in reconciliation hiding missing rows.
- Forgetting tolerance in value comparison (floating rounding).
- SELECT * in production reports.

## Practice (answers in the Q&A above — cover and recall)

1. INNER vs LEFT JOIN?
2. How do you find duplicates?
3. Latest record per portfolio?
4. WHERE vs HAVING?
5. How do you reconcile two holdings tables?
