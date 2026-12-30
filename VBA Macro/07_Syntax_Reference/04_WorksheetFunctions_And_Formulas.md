# 04 — Worksheet Functions and Formulas, Descriptive

For Amit. Simple English. Every major Excel function: **What / Why / When / Example / Mistake**,
plus how to use them from VBA.

## 1. Three ways to use a worksheet function in VBA

| Way | Example | Behaviour on error | When |
|---|---|---|---|
| `Application.WorksheetFunction.VLookup(...)` | `v = WorksheetFunction.VLookup("FL", rng, 2, False)` | **Crashes** macro (error 1004) | When match must exist; wrap On Error |
| `Application.VLookup(...)` | `v = Application.VLookup("FL", rng, 2, False)` | Returns error value; test `IsError(v)` | **Preferred** — safe, professional |
| `Application.Evaluate("...")` / `[ ... ]` | `v = Evaluate("SUM(B2:B10)")` | Returns error value | Array formulas, dynamic text formula |

Also: write formula into cell `ws.Range("C2").Formula = "=VLOOKUP(A2,Lookup!A:B,2,FALSE)"`
— Excel calculates, user sees formula. Use when report must stay live.

Rule: if VBA loop can do it with Dictionary/array faster and clearer, do that.
WorksheetFunction inside a 50,000-row loop is slow.

---

## 2. Reference styles: A1 vs R1C1, absolute vs relative

| Style | Meaning | Example |
|---|---|---|
| A1 | Column letter + row number | `B5` |
| R1C1 | Row number + Column number | `R5C2` = B5 |
| Relative `B5` | Moves when formula copied | Copy down → `B6` |
| Absolute `$B$5` | Fixed row and column | Lookup table never moves |
| Mixed `$B5` / `B$5` | One fixed, one moves | Multiplication table |
| Sheet ref | `Data!B5`, `'My Sheet'!B5` (quotes if space) | |
| Workbook ref | `'[Book2.xlsx]Sheet1'!B5` | External links — fragile |
| Whole column/row | `B:B`, `5:5` | Slow in formulas (1M cells) |
| Intersection (space) | `B2:B10 A5:F5` = B5 | Rare |
| Union (comma) | `SUM(A1:A5,C1:C5)` | |

In VBA: `.Formula` uses A1, `.FormulaR1C1` uses R1C1 with relative offsets
`"=RC[-1]*1.1"` (same row, one column left) — one string fills any range.
**F4 key** cycles $ combinations while editing formula — interview basic.

---

## 3. Lookup functions

| Function | What / Why / When | Example | Mistake |
|---|---|---|---|
| `VLOOKUP(value, table, col, FALSE)` | Find value in first column, return column N. Classic lookup. | `=VLOOKUP(A2,States!A:C,3,FALSE)` | Insert column in table → wrong column silently. `FALSE` forgotten → approximate match wrong answer. |
| `HLOOKUP` | Same, horizontal (first row). Rare. | | |
| `XLOOKUP(value, lookup_range, return_range, if_not_found, match_mode, search_mode)` | Modern replacement (Excel 365/2021+). Any direction, exact default, built-in not-found. | `=XLOOKUP(A2,States!A:A,States!C:C,"Not found")` | Not available in old Excel — file shows `#NAME?`. Check company version. |
| `INDEX(range, row, col)` | Return cell at position. | `=INDEX(C:C,5)` | |
| `MATCH(value, range, 0)` | Position of value. `0`=exact, `1`=largest ≤ (sorted), `-1`=smallest ≥. | `=MATCH("FL",A:A,0)` | |
| `INDEX+MATCH` | Professional VLOOKUP replacement: lookup column anywhere, insert-proof. | `=INDEX(States!C:C,MATCH(A2,States!A:A,0))` | Interview favourite: "why INDEX/MATCH over VLOOKUP?" |
| `XMATCH` | Modern MATCH, reverse search. | | Version issue same as XLOOKUP. |
| `LOOKUP` | Old vector/array form. Avoid new use. | | |
| `CHOOSE(index, v1, v2...)` | Pick by number. | `=CHOOSE(B2,"Low","Med","High")` | |
| `INDIRECT("Sheet!"&A1)` | Build reference from text. Volatile. | | Volatile = recalculates always, slow; breaks if sheet renamed silently `#REF!`. |
| `OFFSET(ref, rows, cols, height, width)` | Shifted range. Volatile. | Dynamic chart range | Volatile; prefer INDEX for dynamic range. |
| `ROW() / COLUMN() / ROWS() / COLUMNS()` | Position/size of reference. | `=ROW()-1` serial number | |
| `ADDRESS(row,col)` | Build address text. | | |
| `TRANSPOSE(range)` | Flip rows/columns. Array formula in old Excel. | | |
| `FILTER / SORT / UNIQUE / SEQUENCE` (365 dynamic arrays) | Spill results: filter rows, sort, unique list, number series. | `=UNIQUE(A2:A1000)` | Old Excel: `#NAME?`. Spill blocked → `#SPILL!`. |
| `GETPIVOTDATA` | Pull value from PivotTable by field names. | Auto-created when clicking pivot cell | Breaks if pivot layout changes. |

CAT example: state factor lookup —
`=XLOOKUP(A2, Factors!A:A, Factors!B:B, 1)` with default factor 1 if state missing.

---

## 4. Conditional aggregates and counting

| Function | What | Example |
|---|---|---|
| `SUMIF(range, criteria, sum_range)` | Sum where condition | `=SUMIF(A:A,"FL",B:B)` total FL TIV |
| `SUMIFS(sum_range, crit_range1, crit1, ...)` | Multiple conditions. **Note sum_range FIRST** (opposite of SUMIF). | `=SUMIFS(B:B,A:A,"FL",C:C,">1000000")` |
| `COUNTIF / COUNTIFS` | Count matching | `=COUNTIFS(A:A,"FL",D:D,"")` missing values in FL |
| `AVERAGEIF / AVERAGEIFS` | Average matching | |
| `MAXIFS / MINIFS` (2019+) | Max/min with conditions | `=MAXIFS(B:B,A:A,"FL")` largest FL location |
| `SUMPRODUCT` | Multiply arrays and sum; conditional sum without CSE; weighted average. | `=SUMPRODUCT((A2:A100="FL")*B2:B100)` |
| `COUNT / COUNTA / COUNTBLANK` | Numbers only / non-empty / empty | Data-quality checks |
| `SUBTOTAL(function_num, range)` | 1=AVERAGE 2=COUNT 3=COUNTA 9=SUM; 101-111 ignore hidden/filtered rows | `=SUBTOTAL(109,B2:B1000)` sum of visible only |
| `AGGREGATE` | Like SUBTOTAL + ignore errors option | |

Criteria syntax: `">100"`, `"<>"&A1`, `"FL*"`, `"*wind*"`, `">="&DATE(2026,1,1)`.
Mistake: criteria `">"&cell` concatenation forgotten → compares text literally.

---

## 5. Logical functions

| Function | What | Example / Mistake |
|---|---|---|
| `IF(test, true, false)` | Branch | Nested IF >3 levels → use IFS or lookup table |
| `IFS(test1,val1,test2,val2...)` | Many branches flat | No TRUE catch-all → `#N/A`; add `TRUE,"Other"` last |
| `AND / OR / NOT / XOR` | Combine tests | AND/OR in array context need SUMPRODUCT tricks |
| `IFERROR(value, fallback)` | Catch any error | Hiding real errors — use narrowly |
| `IFNA(value, fallback)` | Catch only #N/A (lookup miss) | Preferred for lookups |
| `SWITCH(expr, val1,result1,...,default)` | Match exact values | |
| `TRUE() / FALSE()` | Boolean values | |

---

## 6. Text functions

| Function | What | Example |
|---|---|---|
| `LEFT / RIGHT / MID(text,start,n)` | Extract parts | Policy number prefix |
| `LEN` | Length | DQ: length check |
| `FIND` (case-sensitive) / `SEARCH` (not, wildcards) | Position of substring | Extract title from name |
| `SUBSTITUTE(text,old,new,n)` | Replace text | Remove commas/spaces |
| `REPLACE(text,start,n,new)` | Replace by position | Mask account number |
| `TRIM` | Remove extra spaces (not non-breaking space CHAR(160)) | Cleaning client data |
| `CLEAN` | Remove non-printable chars | |
| `UPPER / LOWER / PROPER` | Case | Standardise state codes UPPER |
| `CONCAT / TEXTJOIN(delim,ignore_empty,...)` | Join text; TEXTJOIN modern | `=TEXTJOIN(", ",TRUE,A2:C2)` |
| `TEXT(value, format)` | Number → formatted text | `=TEXT(A2,"dd-mmm-yyyy")` — result is text, can't calculate |
| `VALUE(text)` | Text → number | Fix numbers stored as text |
| `EXACT(a,b)` | Case-sensitive equality | |
| `REPT(text,n)` | Repeat | In-cell bar chart `=REPT("█",B2/10)` |
| `CHAR(n) / CODE(text)` | Character code | CHAR(10) line break in cell |
| `NUMBERVALUE` | Locale-aware text to number | |

---

## 7. Date and time functions

| Function | What | Example / Mistake |
|---|---|---|
| `TODAY() / NOW()` | Current date / datetime. Volatile. | Age calc; volatile recalc |
| `DATE(y,m,d) / TIME(h,m,s)` | Build date | `DATE(2026,12,30)` |
| `YEAR / MONTH / DAY / HOUR / MINUTE / SECOND` | Parts | |
| `EDATE(date, months) / EOMONTH(date, months)` | Shift months / month end | Policy expiry, billing |
| `DATEDIF(start,end,"Y"/"M"/"D"/"YM"/"MD")` | Difference. Hidden function, not in Insert list. | Age/experience years |
| `NETWORKDAYS(start,end,holidays)` | Working days | SLA / turnaround |
| `WORKDAY(date, days, holidays)` | Add working days | Deadline calc |
| `WEEKDAY(date,2)` | Day of week (2 = Mon=1) | |
| `WEEKNUM / ISOWEEKNUM` | Week number | |
| `DATEVALUE(text) / TIMEVALUE` | Text → date | |
| `YEARFRAC` | Fraction of year | Interest accrual |

Mistake: dates stored as text sort wrong and subtract wrong. Check `ISNUMBER(cell)`.
Excel date = days since 1900-01-00; time = fraction of day.

---

## 8. Math and statistical functions

| Group | Functions |
|---|---|
| Basic | `SUM, PRODUCT, ABS, SIGN, MOD, INT, TRUNC, ROUND, ROUNDUP, ROUNDDOWN, MROUND, CEILING.MATH, FLOOR.MATH, POWER, SQRT, EXP, LN, LOG, LOG10, PI, RAND, RANDBETWEEN` |
| Average/spread | `AVERAGE, MEDIAN, MODE.SNGL, STDEV.S (sample), STDEV.P (population), VAR.S, VAR.P, PERCENTILE.INC/EXC, QUARTILE.INC, RANK.EQ, LARGE, SMALL` |
| Distribution | `NORM.DIST, NORM.INV, NORM.S.DIST, BINOM.DIST, POISSON.DIST, EXPON.DIST, GAMMA.DIST, LOGNORM.DIST` — CAT/actuarial relevant |
| Correlation/regression | `CORREL, RSQ, SLOPE, INTERCEPT, FORECAST.LINEAR, TREND, LINEST` |
| Financial | `PMT, PV, FV, NPV, IRR, XNPV, XIRR, RATE, NPER, IPMT, PPMT, EFFECT, NOMINAL` |

Banking example: EMI `=ABS(PMT(8.5%/12, 240, 5000000))`.
Mistake: `STDEV` old name = sample; know S vs P difference for interview.
`RAND` volatile — values change every recalc; paste values to freeze simulation.

---

## 9. Information and error functions

| Function | What |
|---|---|
| `ISBLANK / ISNUMBER / ISTEXT / ISERROR / ISNA / ISLOGICAL / ISFORMULA` | Type checks — DQ validation |
| `TYPE(value)` | 1 number, 2 text, 4 boolean, 16 error, 64 array |
| `ERROR.TYPE` | Which error: 7 = #N/A, 2 = #DIV/0! |
| `NA()` | Produce #N/A deliberately (chart gaps) |
| `CELL("filename",A1)` | File/sheet path of cell |

Error values: `#DIV/0!` divide zero · `#N/A` not found · `#NAME?` typo/unknown function ·
`#REF!` deleted reference · `#VALUE!` wrong type · `#NUM!` invalid number ·
`#NULL!` bad intersection · `#SPILL!` dynamic array blocked · `#CALC!` array calc error.

---

## 10. Array formulas and structured references

- **Legacy CSE array formula:** select range, type formula, Ctrl+Shift+Enter → `{=SUM(A1:A10*B1:B10)}`.
  Modern Excel: just Enter (dynamic arrays).
- **SUMPRODUCT** does array logic without CSE — compatible everywhere.
- **Structured references** (Excel Table): `=SUM(ExposureTable[TIV])`,
  `=[@TIV]*[@Factor]` (this row), `ExposureTable[#Totals]`, `ExposureTable[[#Data],[State]]`.
  Why: readable, auto-expands when rows added. Mistake: table name with spaces needs underscores.
- **LET** (365): name intermediate values `=LET(x,A2*2,x+x)` — faster, readable.
- **LAMBDA** (365): create own function without VBA. Advanced.

---

## 11. Writing formulas from VBA — professional patterns

```vba
' 1. Fill formula down a column in ONE assignment (fast)
ws.Range("D2:D" & lngLast).Formula = "=B2*C2"        ' relative refs adjust per row

' 2. R1C1 same-string fill
ws.Range("D2:D" & lngLast).FormulaR1C1 = "=RC[-2]*RC[-1]"

' 3. Freeze results to values (report snapshot)
With ws.Range("D2:D" & lngLast)
    .Value = .Value
End With

' 4. Safe lookup in VBA
Dim v As Variant
v = Application.VLookup("FL", wsLookup.Range("A:B"), 2, False)
If IsError(v) Then v = 1   ' default factor
```

Mistakes: building formula with comma decimal separator from locale; forgetting `=` sign
(then it's text); formula length > 8192 chars; writing formula cell-by-cell in loop (slow).

## Interview one-liners

- "INDEX/MATCH beats VLOOKUP: any direction, insert-proof, faster on big data."
- "SUMIFS criteria order: sum range first — opposite of SUMIF."
- "Application.VLookup returns error value; WorksheetFunction.VLookup crashes."
- "Volatile functions — TODAY, NOW, RAND, INDIRECT, OFFSET — recalculate always; use sparingly."
- "SUBTOTAL 109 sums visible rows only; SUM includes filtered-out rows."
