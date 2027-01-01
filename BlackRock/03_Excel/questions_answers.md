# Excel — Questions and Answers

Formulas with holdings examples.

## Concepts — what / why / when

### PivotTable
- **What:** Drag-drop groupby summary.
- **Why:** Exposure by sector/country in seconds.
- **When:** Ad-hoc risk questions.
- **Example:** Rows=sector, Values=sum market_value.

### XLOOKUP
- **What:** Modern lookup any direction, exact by default.
- **Why:** Get price/name for security ID.
- **When:** Holdings enrichment.
- **Example:** =XLOOKUP(A2, Prices!A:A, Prices!C:C, "Missing").

### SUMIFS/COUNTIFS
- **What:** Conditional sum/count.
- **Why:** Exposure for one portfolio+sector.
- **When:** Reconciliation checks.
- **Example:** =SUMIFS(value, portfolio,"P1", sector,"Technology").

### INDEX+MATCH
- **What:** Flexible lookup combo, older Excel safe.
- **Why:** Two-way lookup.
- **When:** Report templates.
- **Example:** =INDEX(price_range, MATCH(id, id_range, 0)).

### Conditional formatting
- **What:** Colour rules for breaks/outliers.
- **Why:** Spot missing/negative instantly.
- **When:** DQ review.
- **Example:** Highlight market_value < 0 red.


## Interview questions with proper answers

**Q1. PivotTable steps?**

A: Select data, Insert PivotTable, Rows sector, Values sum market_value, sort descending, check grand total equals source total.

**Q2. XLOOKUP vs VLOOKUP?**

A: XLOOKUP searches any column direction, exact match default, built-in not-found message. VLOOKUP only rightward, column index fragile.

**Q3. SUMIFS example?**

A: =SUMIFS(market_value_range, portfolio_range,"P1", sector_range,"Technology") sums only matching rows.

**Q4. How find duplicates in Excel?**

A: COUNTIF key range >1 with conditional formatting, or Remove Duplicates on a copy after checking — never delete source blindly.

**Q5. How reconcile two sheets?**

A: XLOOKUP other sheet value, difference column, flag ABS(diff)>tolerance, filter breaks, count and total breaks.

**Q6. Absolute vs relative reference?**

A: $A$2 fixed when copying; A2 moves. Use $ for lookup ranges and totals.

**Q7. IFERROR use and risk?**

A: Show 'Missing' instead of #N/A for readability, but do not hide real errors in totals — count missing separately.

**Q8. Data validation?**

A: Dropdown/date/number rules to stop bad input at entry. Prevention better than cleaning later.

**Q9. Chart for exposure?**

A: Bar chart sorted descending for sector exposure; pie only for few slices. Label values and total, title with as-of date.

**Q10. How handle large Excel file?**

A: Use Table, avoid whole-column volatile formulas, Power Query for repeatable cleaning, move heavy logic to SQL/Python.

**Q11. Text vs number problem?**

A: IDs stored as text with leading zeros; numbers stored as text do not sum. Check with ISNUMBER, fix type at import.

**Q12. What is Power Query?**

A: Repeatable import/clean/merge steps inside Excel, refreshable. Good bridge between manual Excel and Python automation.

**Q13. Protect report integrity?**

A: Input cells unlocked/yellow, formula cells locked, version/date in filename, check totals cell with PASS/FAIL.

**Q14. DATEDIF / date checks?**

A: Check stale price date vs report date; flag price older than allowed days.

**Q15. Explain your Excel level.**

A: Advanced: pivot, lookup, conditional summary, dashboards and monthly client reports from CAT work; VBA automation basics.


## Common mistakes

- Hard-typing totals instead of formulas.
- VLOOKUP column index breaking after insert column.
- Hiding errors with IFERROR and losing breaks.
- No as-of date on report.

## Practice (answers in the Q&A above — cover and recall)

1. PivotTable steps?
2. XLOOKUP vs VLOOKUP?
3. SUMIFS example?
4. How find duplicates in Excel?
5. How reconcile two sheets?
