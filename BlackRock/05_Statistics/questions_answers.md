# Statistics — Questions and Answers

Worked intuition first, formula second.

## Concepts — what / why / when

### Mean / median
- **What:** Average vs middle value.
- **Why:** Return centre; median robust to outliers.
- **When:** Performance, loss summary.
- **Example:** Returns 2,3,100: mean 35, median 3.

### Variance / std dev
- **What:** Spread around mean; std dev in original units.
- **Why:** Volatility = std dev of returns.
- **When:** Risk measurement.
- **Example:** Higher std dev = wider swings.

### Correlation
- **What:** -1 to +1 linear co-movement.
- **Why:** Diversification: low correlation reduces portfolio risk.
- **When:** Portfolio construction.
- **Example:** +1 same direction, 0 no linear link, -1 opposite.

### Percentile
- **What:** Value below which x% of data falls.
- **Why:** VaR is a loss percentile.
- **When:** Risk limits.
- **Example:** 99th percentile loss: 1% days worse.

### Normal distribution
- **What:** Bell curve, mean + std dev describe it.
- **Why:** Parametric VaR assumption — check fat tails.
- **When:** Risk models.
- **Example:** 68% within 1 std dev approx.


## Interview questions with proper answers

**Q1. Mean vs median with outlier?**

A: Mean pulled by extreme value, median stable. Report both for returns/losses and explain difference.

**Q2. Variance vs standard deviation?**

A: Variance is average squared distance from mean; std dev is square root, same units as data, easier to explain as volatility.

**Q3. What is volatility?**

A: Standard deviation of returns, usually annualised. Higher volatility means larger up/down swings, higher risk.

**Q4. Correlation 0.8 meaning?**

A: Strong positive linear relationship: assets tend to move same direction. Not causation, and correlation can rise in crisis.

**Q5. Diversification why works?**

A: Combining assets that do not move perfectly together reduces portfolio variance for same expected return.

**Q6. Percentile vs percentage?**

A: Percentage is part of 100. Percentile is rank position: 90th percentile return beats 90% of observations.

**Q7. Sample vs population std dev?**

A: Sample divides by n-1 (Bessel correction) estimating population from sample; population divides by n. State which you use.

**Q8. What is a distribution?**

A: How values spread: centre, spread, shape, tails. Risk cares most about left tail losses.

**Q9. Fat tail meaning?**

A: Extreme losses happen more often than normal distribution predicts. Historical VaR/stress test help see this.

**Q10. Hypothesis / significance simple?**

A: Is observed difference real or random noise? p-value small means data unlikely under no-effect assumption. Do not overclaim.

**Q11. Regression simple?**

A: Model relationship Y from X; coefficient = change in Y per unit X. Check residuals and outliers, correlation is not causation.

**Q12. Annualising daily volatility?**

A: Daily std dev * sqrt(252 trading days), assuming independent returns. State assumption.

**Q13. Expected value?**

A: Probability-weighted average outcome: sum(probability * value). Expected loss in CAT and credit risk uses same idea.

**Q14. Skewness?**

A: Asymmetry: right skew long positive tail, left skew long loss tail. Median vs mean gap hints skew.

**Q15. How explain statistics to stakeholder?**

A: Simple words, one chart, one example, state limitation. 'In simple terms, typical swing is X, worst 1% days were worse than Y.'


## Common mistakes

- Mean only with outliers.
- Correlation = causation claim.
- Annualising without sqrt time / assumption.
- Normal assumption ignoring fat tails.

## Practice (answers in the Q&A above — cover and recall)

1. Mean vs median with outlier?
2. Variance vs standard deviation?
3. What is volatility?
4. Correlation 0.8 meaning?
5. Diversification why works?
