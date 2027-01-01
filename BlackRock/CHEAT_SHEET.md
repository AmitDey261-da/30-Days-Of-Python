# BlackRock Analytics / Risk Data — One-Page Cheat Sheet

## SQL in 30 seconds
- JOIN types: INNER = match both; LEFT = all left + match; FULL = all both.
- Reconcile A with B: LEFT JOIN + `WHERE b.id IS NULL` finds missing in B.
- Window: `ROW_NUMBER() OVER (PARTITION BY portfolio ORDER BY date DESC)`.
- Latest record per group = CTE + ROW_NUMBER = 1.
- Duplicates: `GROUP BY key HAVING COUNT(*) > 1`.
- NULL is not zero: `COALESCE(x,0)`, test with `IS NULL`, never `= NULL`.

## Python / Pandas in 30 seconds
- `df[df.col > 0]`, `groupby(...).sum()`, `merge(how='left')` = SQL LEFT JOIN.
- Missing: `isna().sum()`; duplicates: `duplicated().sum()`.
- Always check shape, dtypes, totals before and after a merge (row explosion).

## Excel in 30 seconds
- Pivot = groupby summary. XLOOKUP > VLOOKUP (any direction, exact default).
- SUMIFS/COUNTIFS = conditional totals. INDEX+MATCH = flexible lookup.

## Statistics in 30 seconds
- Mean = average (sensitive to outliers); median = middle (robust).
- Variance/standard deviation = spread. Correlation -1..+1 = move together.
- Percentile: 99th percentile loss = only 1% of days were worse.

## Risk in 30 seconds
- **VaR (99%, 1-day) ₹10 lakh:** on 99% of days loss should not exceed
  ₹10 lakh; 1% of days can be worse. VaR does not say how bad the worst is.
- **Expected shortfall:** average loss on the worst days beyond VaR.
- **Stress test:** "what if market falls 20%?" — scenario loss, no probability.
- **Exposure:** how much money is at risk in a position/sector/country.
- **Holdings:** what the portfolio owns. **Performance:** return vs benchmark.

## Data quality in 30 seconds
Completeness, accuracy, consistency, timeliness, uniqueness, validity.
Reconcile → find breaks → root cause → fix at source → document → re-check.

## Interview lines you can say
- "I reconcile A with B and investigate every discrepancy to root cause."
- "In simple terms, VaR is the loss we do not expect to exceed on 99% of days."
- "My base is SQL Server and Python; Aladdin is new to me and I will learn it fast."
- Salary: anchor on role market value; do not volunteer current pay.
