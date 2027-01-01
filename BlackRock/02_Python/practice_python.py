"""BlackRock-style holdings analysis, standard library only. Run: python practice_python.py"""
import csv, io
from collections import defaultdict

DATA = """portfolio,security,sector,country,market_value,price
P1,S1,Technology,US,500000,100
P1,S2,Technology,US,300000,50
P1,S3,Energy,IN,200000,
P2,S1,Technology,US,400000,100
P2,S4,Finance,GB,600000,25
"""

def main():
    rows = list(csv.DictReader(io.StringIO(DATA)))
    for r in rows:
        r["market_value"] = float(r["market_value"])
    total = sum(r["market_value"] for r in rows)
    assert total == 2000000, total
    # Exposure by sector (Pandas: df.groupby("sector")["market_value"].sum())
    by_sector = defaultdict(float)
    for r in rows:
        by_sector[r["sector"]] += r["market_value"]
    print("Total market value:", total)
    for sector, value in sorted(by_sector.items(), key=lambda x: -x[1]):
        print(f"{sector}: {value:,.0f} ({value/total*100:.1f}%)")
    # Data quality: missing price breaks
    breaks = [r for r in rows if not r["price"]]
    print("Missing price breaks:", [(r["portfolio"], r["security"]) for r in breaks])
    assert len(breaks) == 1
    # Top holding per portfolio
    for pf in sorted({r["portfolio"] for r in rows}):
        top = max((r for r in rows if r["portfolio"] == pf), key=lambda r: r["market_value"])
        print(pf, "top:", top["security"], top["market_value"])
    print("All checks passed.")

if __name__ == "__main__":
    main()
