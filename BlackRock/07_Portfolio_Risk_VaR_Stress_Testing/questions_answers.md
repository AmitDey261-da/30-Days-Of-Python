# Portfolio Risk / VaR / Stress Testing — Q&A

Tail-risk thinking transfers directly from CAT PML/EP curves.

## Concepts — what / why / when

### VaR
- **What:** Loss threshold at confidence level over horizon.
- **Why:** One comparable risk number with limit.
- **When:** Daily risk reporting.
- **Example:** 99% 1-day VaR ₹10L: 1% days worse.

### Historical VaR
- **What:** Sort actual past losses, take percentile.
- **Why:** No normal assumption, sees fat tail in sample.
- **When:** When history representative.
- **Example:** 250 days, 99% = ~3rd worst loss.

### Parametric VaR
- **What:** Mean/std dev + normal quantile.
- **Why:** Fast, formula clear.
- **When:** Stable normal-ish returns.
- **Example:** VaR = -(mean - 2.33*sigma) * value at 99%.

### Expected shortfall
- **What:** Average loss beyond VaR.
- **Why:** VaR ignores how bad worst is; ES does not.
- **When:** Tail risk.
- **Example:** Worst 1% average loss.

### Stress testing
- **What:** Scenario loss, e.g. equity -20%, rates +100bp.
- **Why:** Shows crisis impact VaR may miss.
- **When:** Limit setting, regulator.
- **Example:** No probability attached.

### Backtesting
- **What:** Compare VaR vs actual next-day P&L exceptions.
- **Why:** Validates model.
- **When:** Model risk.
- **Example:** 99% VaR expect ~2-3 exceptions/year.


## Interview questions with proper answers

**Q1. Define VaR in one line.**

A: VaR is the loss we do not expect to exceed with given confidence over given horizon, e.g. 99% 1-day VaR ₹10 lakh means about 1% of days loss can exceed ₹10 lakh.

**Q2. VaR limitation?**

A: Does not tell how bad beyond threshold, depends on history/assumptions, not additive simply. Pair with expected shortfall and stress tests.

**Q3. Historical vs parametric vs Monte Carlo?**

A: Historical uses actual past returns sorted. Parametric assumes distribution formula. Monte Carlo simulates many random scenarios from model. Trade-off realism, assumption, compute.

**Q4. Expected shortfall vs VaR?**

A: ES averages losses in worst tail beyond VaR, better tail measure, harder to estimate with little data.

**Q5. Stress test example?**

A: Equity -20%, credit spreads widen, INR -5%: revalue holdings, report loss by portfolio/sector, compare limit. Scenario, not forecast.

**Q6. Sensitivity / Greeks simple?**

A: Change in value for small input move: DV01 for rates, delta for equity. Explains which risk factor drives VaR.

**Q7. Backtesting exception?**

A: Day actual loss exceeds VaR. Too many exceptions = model underestimates risk; investigate, do not hide.

**Q8. VaR horizon scaling?**

A: 1-day to 10-day approx multiply sqrt(10) under independence assumption. State assumption, liquidity may break it.

**Q9. Diversification benefit in VaR?**

A: Portfolio VaR less than sum of standalone VaRs when correlations < 1. Difference is diversification benefit.

**Q10. Risk limit breach action?**

A: Verify data first, confirm breach real, escalate per policy, explain driver, propose hedge/reduce, document. Never adjust data to pass limit.

**Q11. CAT transfer to VaR?**

A: CAT EP curve/PML is similar tail thinking: loss at return period. VaR percentile and PML both ask how bad tail loss can be.

**Q12. What data VaR needs?**

A: Clean holdings, prices, FX, risk factor history, mapping security to risk factors. Bad mapping/price = wrong VaR.


## Common mistakes

- Saying VaR is maximum possible loss.
- No confidence/horizon with VaR number.
- Stress test presented as prediction.
- Ignoring data/mapping quality.

## Practice (answers in the Q&A above — cover and recall)

1. Define VaR in one line.
2. VaR limitation?
3. Historical vs parametric vs Monte Carlo?
4. Expected shortfall vs VaR?
5. Stress test example?
