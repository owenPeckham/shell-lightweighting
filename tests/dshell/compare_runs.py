"""Bit-exact comparison of two dshell run directories (constant_mass regression guard, PLAN R5).

    python tests/dshell/compare_runs.py <run_dir_a> <run_dir_b> [--rtol 1e-6]

The pre-change code is not bit-reproducible run to run (pyamg's smoothed-aggregation setup differs at ~1e-13 between
identical calls, LWR P0), so the guard is run with --rtol 1e-6: numbers equal to 6 significant digits, everything else
(strings, integers, region lists, decisions) exactly equal.

Compares evaluations.csv, mass_sweep.csv, regions.csv and escape_holes.csv cell by cell (timing columns excluded) and
the numeric baseline/best/decision blocks of run_info.json. Exit 0 = identical, 1 = differences (listed)."""
import csv
import json
import os
import sys

RTOL = 0.0
SKIP = ("time", "t_assemble", "t_amg_setup", "t_solve", "rel_residual", "cg_iterations")
# rel_residual and cg_iterations are solver noise: the AMG setup varies run to run (old code too), so the final CG
# residual moves at ~1e-12 and the iteration count by +-1 when it sits at the tolerance
SKIP_KEYS = ("mesh",)
# best.mesh: the exported surface's statistics, changed on purpose by the watertight export (dshell/export.py,
# 2026-12-14); not part of the optimisation


def rows(path):
    if not os.path.isfile(path):
        return None
    with open(path, newline="") as f:
        return [{k: v for k, v in r.items() if not any(s in k for s in SKIP)} for r in csv.DictReader(f)]


def close(x, y):
    if RTOL <= 0 or isinstance(x, bool) or isinstance(y, bool):
        return False
    try:
        a, b = float(x), float(y)
    except (TypeError, ValueError):
        return False
    return abs(a - b) <= RTOL * max(abs(a), abs(b))


def diff(x, y, path, out):
    """Recursive comparison over the keys both sides have (new keys added by later code are ignored)."""
    if isinstance(x, dict) and isinstance(y, dict):
        for k in x.keys() & y.keys():
            if not any(s in k for s in SKIP) and k not in SKIP_KEYS:
                diff(x[k], y[k], f"{path}.{k}", out)
    elif isinstance(x, list) and isinstance(y, list) and len(x) == len(y):
        for i, (p, q) in enumerate(zip(x, y)):
            diff(p, q, f"{path}[{i}]", out)
    elif x != y and not close(x, y):
        out.append(f"{path}: {x!r} != {y!r}")


def main(a, b):
    diffs = []
    for name in ("evaluations.csv", "mass_sweep.csv", "regions.csv", "escape_holes.csv"):
        ra, rb = rows(os.path.join(a, name)), rows(os.path.join(b, name))
        if (ra is None) != (rb is None) or (ra is not None and len(ra) != len(rb)):
            diffs.append(f"{name}: missing or different row count")
            continue
        for i, (x, y) in enumerate(zip(ra or [], rb or [])):
            for k in x.keys() & y.keys():
                if x[k] != y[k] and not close(x[k], y[k]):
                    diffs.append(f"{name} row {i} {k}: {x[k]} != {y[k]}")
    ia = json.load(open(os.path.join(a, "run_info.json")))
    ib = json.load(open(os.path.join(b, "run_info.json")))
    for key in ("baseline", "best", "decision", "rank_order", "segmentation", "grid"):
        diff(ia.get(key), ib.get(key), f"run_info.{key}", diffs)
    print("IDENTICAL" if not diffs else "DIFFERENT:\n" + "\n".join(diffs[:40]))
    return 0 if not diffs else 1


if __name__ == "__main__":
    if "--rtol" in sys.argv:
        RTOL = float(sys.argv[sys.argv.index("--rtol") + 1])
    sys.exit(main(*sys.argv[1:3]))
