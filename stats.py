"""Exact McNemar test between two runs on the same files: python stats.py results/A.json results/B.json"""
import json, sys
from math import comb
a, b = (json.load(open(f))["files"] for f in sys.argv[1:3])
only_a = sum(a[k]["exact"] and not b[k]["exact"] for k in a)
only_b = sum(b[k]["exact"] and not a[k]["exact"] for k in a)
n, m = only_a + only_b, min(only_a, only_b)
p = min(1.0, 2 * sum(comb(n, i) for i in range(m + 1)) / 2 ** n) if n else 1.0
print(f"only A exact: {only_a}, only B exact: {only_b}, exact McNemar p = {p:.3f}")
