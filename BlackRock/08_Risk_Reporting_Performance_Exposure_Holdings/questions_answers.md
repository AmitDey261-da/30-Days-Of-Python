# Risk Reporting / Performance / Exposure / Holdings — Q&A

What you will actually produce.

## Concepts — what / why / when

### Risk reporting
- **What:** Daily VaR/exposure/limit pack with commentary.
- **Why:** Managers/regulators decide from it.
- **When:** Every morning deadline.
- **Example:** VaR change + driver + breach flag.

### Performance
- **What:** Return vs benchmark, attribution by sector/security.
- **Why:** Explain where return came from.
- **When:** Monthly review.
- **Example:** Selection vs allocation effect simple.

### Exposure analysis
- **What:** Market value/weight by sector, country, currency, issuer.
- **Why:** Concentration risk visible.
- **When:** Limit monitoring.
- **Example:** Top issuer 12% = concentration flag.

### Holdings analysis
- **What:** Positions, quantity, price, value, weight, change.
- **Why:** Base truth for risk/performance.
- **When:** Reconciliation first.
- **Example:** New/exited/increased positions.

### Commentary
- **What:** Why number moved, in simple words.
- **Why:** Number without reason is not insight.
- **When:** Every report.
- **Example:** VaR up due equity exposure up + volatility up.


## Interview questions with proper answers

**Q1. Daily risk report contents?**

A: As-of date, portfolio value, VaR/ES, exposure by sector/country/currency, top holdings, limit utilisation/breaches, day change with driver commentary, data breaks pending.

**Q2. Exposure vs holdings difference?**

A: Holdings are individual positions. Exposure aggregates holdings by risk bucket (sector/country/issuer) to see concentration.

**Q3. Performance attribution simple?**

A: Split excess return into allocation (sector weight choice) and selection (security choice inside sector), plus interaction/currency.

**Q4. How explain VaR increase?**

A: Decompose: position change, market volatility change, correlation/mapping change, data correction. Quantify each, do not guess.

**Q5. Top holdings concentration check?**

A: Weight per issuer, flag above limit, check related issuers/group exposure, liquidity of large position.

**Q6. Report QC before sending?**

A: Totals tie to source, as-of date correct, no missing price, breach flags correct, prior day comparison sane, file/version named clearly.

**Q7. Stakeholder asks urgent ad-hoc?**

A: Clarify exact question/date/portfolio, deliver small verified cut first, state limitation, follow with full analysis.

**Q8. Dashboard design principles?**

A: Answer first, few charts, sorted bars, consistent colours, units/date/source on page, drill-down table below.

**Q9. Tracking error?**

A: Std dev of excess return vs benchmark. Higher means portfolio behaves less like benchmark.

**Q10. Turnover simple?**

A: How much portfolio bought/sold in period relative to value. High turnover = cost and tax impact.

**Q11. Cash drag?**

A: Uninvested cash lowers return in rising market, cushions fall. Report cash weight explicitly.

**Q12. CAT reporting transfer?**

A: Monthly exposure/loss report and dashboard to counterpart is same discipline: validated data, clear exhibit, commentary, deadline.


## Common mistakes

- Sending report without as-of date.
- Number without driver commentary.
- Totals not tied to source.
- Chart with no units.

## Practice (answers in the Q&A above — cover and recall)

1. Daily risk report contents?
2. Exposure vs holdings difference?
3. Performance attribution simple?
4. How explain VaR increase?
5. Top holdings concentration check?
