"""Historical VaR, expected shortfall, stress test. Run: python var_stress_testing.py"""
import math

# Daily losses in lakh, positive = loss. 100 days synthetic teaching data.
losses = [i * 0.1 for i in range(1, 101)]  # 0.1 .. 10.0
s = sorted(losses)
def percentile(data, p):
    return data[math.ceil(p / 100 * len(data)) - 1]

var99 = percentile(s, 99)
assert var99 == 9.9, var99
tail = [x for x in s if x > var99]
es99 = sum(tail) / len(tail) if tail else var99
assert es99 == 10.0
print(f"99% 1-day historical VaR = {var99:.1f} lakh; ES beyond VaR = {es99:.1f} lakh")
print("Meaning: about 1% of days loss exceeded VaR in this sample.")

# Stress test: equity holdings fall 20%, bonds fall 2%
holdings = {"Equity": 600, "Bond": 400}  # lakh
stress_loss = holdings["Equity"] * 0.20 + holdings["Bond"] * 0.02
assert stress_loss == 128
print(f"Stress loss (equity -20%, bond -2%) = {stress_loss:.0f} lakh on 1000 lakh portfolio")
print("All checks passed.")
