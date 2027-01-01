"""Portfolio exposure project on sample_holdings.csv. Run from this folder or repo root."""
import csv, os
from collections import defaultdict

here = os.path.dirname(os.path.abspath(__file__))
path = os.path.join(here, "sample_holdings.csv")
rows = list(csv.DictReader(open(path, encoding="utf-8")))
for r in rows:
    r["market_value"] = float(r["market_value"])
    assert abs(float(r["quantity"]) * float(r["price"]) - r["market_value"]) < 0.01
total = sum(r["market_value"] for r in rows)
assert total == 2000000
by_sector = defaultdict(float)
for r in rows: by_sector[r["sector"]] += r["market_value"]
print(f"Total {total:,.0f}")
for k, v in sorted(by_sector.items(), key=lambda x: -x[1]):
    print(k, f"{v:,.0f}", f"{v/total*100:.1f}%")
print("All checks passed.")
