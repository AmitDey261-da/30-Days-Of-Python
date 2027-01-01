"""Statistics worked examples, verified. Run: python statistics_examples.py"""
import statistics, math

returns = [0.02, 0.03, 1.00]  # outlier example in percent-like units
assert round(statistics.mean(returns), 4) == 0.35
assert statistics.median(returns) == 0.03
print("mean", statistics.mean(returns), "median", statistics.median(returns))

daily = [0.01, -0.02, 0.015, -0.005, 0.02]
sd = statistics.stdev(daily)  # sample
print("daily stdev", round(sd, 6), "annualised", round(sd * math.sqrt(252), 6))
assert sd > 0

losses = sorted([10, 20, 30, 40, 50, 60, 70, 80, 90, 100])
# nearest-rank 90th percentile
p90 = losses[math.ceil(0.90 * len(losses)) - 1]
assert p90 == 90
print("90th percentile loss", p90)
print("All checks passed.")
