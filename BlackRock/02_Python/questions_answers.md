# Python — Questions and Answers

Pandas for data, plain Python for logic and automation.

## Concepts — what / why / when

### Pandas DataFrame
- **What:** Table in Python with rows/columns.
- **Why:** Clean, join, summarise holdings data fast.
- **When:** Reporting automation.
- **Example:** df.groupby('sector')['market_value'].sum().

### Merge = SQL join
- **What:** Combine DataFrames on keys with how=inner/left/right/outer.
- **Why:** Holdings + prices.
- **When:** Reconciliation.
- **Example:** pd.merge(h, p, on='security_id', how='left').

### Missing values
- **What:** NaN/blank where data should be.
- **Why:** Missing price = wrong valuation.
- **When:** DQ checks first step.
- **Example:** df.isna().sum().

### Groupby
- **What:** Split-apply-combine summary.
- **Why:** Exposure by sector/country.
- **When:** Risk reporting.
- **Example:** Same as SQL GROUP BY.

### Automation script
- **What:** Repeatable .py file instead of manual Excel steps.
- **Why:** Daily report in minutes, fewer errors.
- **When:** Recurring reporting.
- **Example:** Read CSV, validate, summarise, write Excel/CSV.


## Interview questions with proper answers

**Q1. List vs tuple vs set vs dict?**

A: List ordered changeable; tuple ordered fixed; set unique unordered; dict key-value pairs. Use set for unique security IDs, dict for lookup.

**Q2. What is Pandas merge how='left'?**

A: Same as SQL LEFT JOIN: keep all left rows, NULL/NaN where right side missing — perfect to find missing prices.

**Q3. How check missing and duplicates?**

A: df.isna().sum() per column; df.duplicated(subset=keys).sum(). Investigate before dropping.

**Q4. Groupby example?**

A: df.groupby('sector', as_index=False)['market_value'].sum() gives exposure by sector.

**Q5. How avoid merge row explosion?**

A: Check key uniqueness on both sides before merge, compare row count and totals before/after. Duplicate keys multiply rows.

**Q6. Function vs lambda?**

A: Named function for reusable logic with docstring; lambda for short one-line sort/filter key.

**Q7. Try/except use?**

A: Handle expected errors (file missing, bad value) with clear message; never silently pass and hide a data problem.

**Q8. List comprehension?**

A: [x*2 for x in values if x > 0] — short readable transform/filter. Keep simple, not clever.

**Q9. How read Excel/CSV safely?**

A: pd.read_csv/read_excel with dtype for IDs as string, parse dates, then check shape, head, dtypes, nulls.

**Q10. Virtual environment / packages?**

A: Isolated project packages with pip; requirements.txt records versions. In interview, honesty: Pandas/NumPy base, learning deeper.

**Q11. How automate a daily report?**

A: Script: read inputs, validate counts/totals, transform, write output with date in filename, log rows and breaks, fail loudly on missing file.

**Q12. Mutable vs immutable?**

A: List/dict change in place; string/tuple/int do not. Copy DataFrame with .copy() before modifying a slice to avoid warnings.

**Q13. What is an API in simple terms?**

A: A defined way for programs to request data from another system. I have consumed files/SQL mainly; I understand request/response and JSON basics.

**Q14. Explain your Python level honestly.**

A: Intermediate: Pandas cleaning, merge, groupby, reporting automation from CAT data work. I am deepening functions, testing and statistics for risk analytics.

**Q15. How test your script?**

A: Small sample with known answer, assert totals, edge cases: empty file, missing price, duplicate key. Print/log checks.

**Q16. Datetime handling?**

A: pd.to_datetime, filter as_of date exactly, beware timezone and month-end. Never mix report dates.

**Q17. NumPy use?**

A: Fast numeric arrays, mean/std/percentile for returns and VaR: np.percentile(losses, 99).

**Q18. String cleaning for IDs?**

A: strip, upper, keep leading zeros by reading ID as string. Security IDs must match exactly across systems.

**Q19. What is PEP8 / readable code?**

A: Clear names, small functions, comments why not what, consistent formatting. Reviewer should understand without asking.

**Q20. Pandas pivot_table?**

A: Excel pivot in Python: index=sector, values=market_value, aggfunc=sum. Add margins for total and check against source total.


## Common mistakes

- Dropping missing rows without investigating.
- Merge without checking duplicate keys.
- Hard-coding file paths/dates in daily script.
- Claiming advanced Python/ML you cannot demonstrate.

## Practice (answers in the Q&A above — cover and recall)

1. List vs tuple vs set vs dict?
2. What is Pandas merge how='left'?
3. How check missing and duplicates?
4. Groupby example?
5. How avoid merge row explosion?
