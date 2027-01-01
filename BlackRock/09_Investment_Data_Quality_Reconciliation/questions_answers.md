# Investment Data Quality / Reconciliation — Q&A

Method from CAT exposure DQ, applied to holdings.

## Concepts — what / why / when

### DQ dimensions
- **What:** Completeness, accuracy, consistency, timeliness, uniqueness, validity.
- **Why:** Structured checks, not random eyeballing.
- **When:** Every feed.
- **Example:** Missing price = completeness fail.

### Reconciliation
- **What:** Compare two sources, list and clear breaks.
- **Why:** Trust in holdings/value.
- **When:** Daily.
- **Example:** Custodian vs internal system.

### Break types
- **What:** Missing, extra, quantity mismatch, price mismatch, FX, corporate action, timing.
- **Why:** Root cause category speeds fix.
- **When:** Break ageing report.
- **Example:** Timing break clears next day; price break needs source fix.

### Tolerance
- **What:** Allowed small difference, e.g. 0.01 currency.
- **Why:** Avoid noise, catch material breaks.
- **When:** Value comparison.
- **Example:** Materiality by portfolio size.

### Root cause + prevention
- **What:** Fix source/process, not only today's row.
- **Why:** Break should not repeat daily.
- **When:** Post-incident.
- **Example:** Add validation at import.


## Interview questions with proper answers

**Q1. Your DQ process end to end?**

A: Profile data, run completeness/validity/duplicate checks, reconcile totals and records to source, investigate breaks to root cause, fix at source, re-run checks, document and report status.

**Q2. Reconciliation break investigation steps?**

A: Confirm keys/date/currency, check timing and corporate action, compare quantity then price then FX, trace to source feed, escalate owner with evidence.

**Q3. Missing price action?**

A: Flag position, check alternate approved source/stale price policy, do not value at zero silently, disclose impact on NAV/risk.

**Q4. Duplicate holding action?**

A: Check lot/trade level validity, source duplicate feed vs true multiple lots, remove only with evidence and audit trail.

**Q5. Negative quantity/value?**

A: Can be valid short/derivative or error. Check asset class rule; in CAT I corrected negative premium to zero per business rule — always follow documented rule, not assumption.

**Q6. Data lineage?**

A: Where data came from, transformations applied, who/when. Needed to debug break and satisfy audit.

**Q7. Control design?**

A: Preventive validation at entry, detective reconciliation after load, corrective workflow with owner/SLA, evidence retained.

**Q8. Ageing breaks?**

A: Report breaks by age/owner/materiality, escalate old material breaks, trend root causes monthly.

**Q9. SQL/Python reconciliation automation?**

A: Full outer join / outer merge, status flag, tolerance, break summary counts and value, output dated break file. Examples in this folder.

**Q10. Stakeholder communication on break?**

A: Impact first: which portfolio, value at risk, report delay or not, ETA, workaround. Simple words, no blame.

**Q11. AIIC story as DQ evidence?**

A: Address mismatch after import, resolved from source system via SQL backend, handled 0 TIV/negative premium by rule, delivered monthly report/dashboard. Same method for holdings breaks.

**Q12. Master data / security master?**

A: Golden record for security attributes. Wrong sector/country mapping distorts exposure even if value correct.


## Common mistakes

- Forcing totals to match.
- Fixing row without root cause.
- Zero-valuing missing price silently.
- No audit trail.

## Practice (answers in the Q&A above — cover and recall)

1. Your DQ process end to end?
2. Reconciliation break investigation steps?
3. Missing price action?
4. Duplicate holding action?
5. Negative quantity/value?
