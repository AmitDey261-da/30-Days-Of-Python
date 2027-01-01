"""Reconciliation breaks, standard library. Run: python reconciliation_examples.py"""
A = {("P1","S1"): 500000, ("P1","S2"): 300000, ("P1","S3"): 200000}
B = {("P1","S1"): 500000, ("P1","S2"): 299000, ("P1","S4"): 100000}
TOL = 0.01
breaks = []
for key in sorted(set(A) | set(B)):
    if key not in A: breaks.append((key, "Missing in A"))
    elif key not in B: breaks.append((key, "Missing in B"))
    elif abs(A[key] - B[key]) > TOL: breaks.append((key, f"Value mismatch {A[key]-B[key]:,.0f}"))
for k, s in breaks: print(k, s)
assert len(breaks) == 3
print("All checks passed.")
