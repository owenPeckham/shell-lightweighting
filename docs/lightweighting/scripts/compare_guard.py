"""Regression guard (PLAN §4): compare history.csv files on their shared non-timing columns.
Usage: python compare_guard.py <golden> <new> [--rtol R]   → exit 0 PASS, 1 FAIL.
The pre-study code is not bit-reproducible (GPU geometry atomics: two runs of 047a512 differ at ~1e-10 relative), so
the guard passes when every numeric value agrees to rtol (default 1e-6) or atol (1e-9, for values near 0 such as mass_err) and every string column (governing, etc.) and
the row count match exactly. It prints the largest relative difference per column."""
import argparse
import csv
import math
import sys

SKIP = ("t_", "gpu_", "host_", "hours")


def load(p):
    with open(p, newline="") as f:
        return list(csv.DictReader(f))


ap = argparse.ArgumentParser()
ap.add_argument("golden"); ap.add_argument("new"); ap.add_argument("--rtol", type=float, default=1e-6)
ap.add_argument("--atol", type=float, default=1e-9)
a = ap.parse_args()
A, B = load(a.golden), load(a.new)
cols = [c for c in A[0] if c in B[0] and not c.startswith(SKIP)]
worst, bad = {}, []
for i, (ra, rb) in enumerate(zip(A, B)):
    for c in cols:
        x, y = ra[c], rb[c]
        try:
            fx, fy = float(x), float(y)
        except ValueError:
            if x != y:
                bad.append((i, c, x, y))
            continue
        if math.isnan(fx) and math.isnan(fy):
            continue
        r = abs(fx - fy) / max(abs(fx), abs(fy), 1e-300) if fx != fy else 0.0
        worst[c] = max(worst.get(c, 0.0), r)
        if not (r <= a.rtol or abs(fx - fy) <= a.atol):
            bad.append((i, c, x, y))
ok = len(A) == len(B) and not bad
top = sorted(worst.items(), key=lambda kv: -kv[1])[:6]
print(f"rows {len(A)} vs {len(B)}, {len(cols)} columns, rtol {a.rtol:g}: {len(bad)} failures -> {'PASS' if ok else 'FAIL'}")
print("  largest relative differences: " + ", ".join(f"{c} {r:.1e}" for c, r in top))
for x in bad[:10]:
    print("  row %d %s: %s != %s" % x)
sys.exit(0 if ok else 1)
