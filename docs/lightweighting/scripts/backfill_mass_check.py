"""PLAN §13 C3: add mass.solid_reference_check to existing cshell summary.json files (from mass.solid_g; masses only).
Usage: python backfill_mass_check.py <run dir> [...]   (run dirs containing summary.json and config_used.json)"""
import json
import os
import sys

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", "..", ".."))
from cshell import config as ccfg  # noqa: E402

for rd in sys.argv[1:]:
    p = os.path.join(rd, "summary.json")
    if not os.path.exists(p):
        continue
    S = json.load(open(p))
    m = S.get("mass") or {}
    cfg = dict(ccfg.DEFAULTS, name=S.get("name"))
    chk = ccfg.solid_mass_check(cfg, m.get("solid_g"))
    if chk is None:
        print(f"{rd}: no solid_g or no reference"); continue
    m["solid_reference_check"] = chk
    S["mass"] = m
    tmp = p + ".tmp"
    json.dump(S, open(tmp, "w"), indent=1, default=float)
    os.replace(tmp, p)
    print(f"{rd}: solid {chk['solid_g']:.3f} g vs {chk['reference_g']} g ({chk['rel_error']:+.2%}) {'OK' if chk['ok'] else 'FAIL'}")
