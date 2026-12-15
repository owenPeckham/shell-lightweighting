"""
Lightweight mode and the constant_mass regression guard (PLAN_lightweighting §3.5):
    python -m pytest tests/dshell/test_lightweight.py -q      (~5 min on one CPU socket; dshell/cluster/cpu_test.sh)

- lightweight tiny cases (B2 rod in bending: accepted; B3 column in compression: stays solid; FE 0.8 mm, check grid 0.4 mm): runs end to end, and an accepted design meets
  c <= c* and lambda1 >= lambda* with m = 0 on both grids with a positive saving; else the solid is kept with a reason
- uniform-shell comparator (search.mode = "uniform") on the same case
- constant_mass on the B3 golden config reproduces the pre-change output (runs_dshell/LWR_golden/B3_column_cm,
  made by commit d66c538) to rtol 1e-6 (the old code itself differs run to run at ~1e-13; see compare_runs.py)
Outputs go to $DSHELL_TEST_OUT (default runs_dshell/LWR_tests, else a temporary directory).
"""
import csv
import json
import os
import subprocess
import sys
import tempfile

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, ROOT)
from dshell import optimise  # noqa: E402

GOLD = os.path.join(ROOT, "tests", "dshell", "golden")


def _out():
    d = os.environ.get("DSHELL_TEST_OUT") or (os.path.join(ROOT, "runs_dshell", "LWR_tests")
                                              if os.path.isdir(os.path.join(ROOT, "runs_dshell")) else tempfile.mkdtemp())
    os.makedirs(d, exist_ok=True)
    return d


def _check_lightweight(run_dir):
    info = json.load(open(os.path.join(run_dir, "run_info.json")))
    lw = info["lightweight"]
    assert info["decision"]["reason"]
    assert os.path.isfile(os.path.join(run_dir, "history.csv")) and info.get("peak_rss_GB")
    assert lw["reference"]["buckling_converged"]
    hist = list(csv.DictReader(open(os.path.join(run_dir, "history.csv"))))
    assert hist[0]["stage"] == "reference" and hist[0]["eig_iterations"]
    if lw["accepted"]:
        sel = lw["selected"]
        assert sel["saving"] > 0 and sel["c_ratio"] <= 1 and sel["lam_ratio"] >= 1
        assert lw["check"]["attempts"][-1]["check_pass"] and lw["check"]["attempts"][-1]["opt_pass"]
        assert os.path.isfile(os.path.join(run_dir, "final_design.step"))
    return info


def test_lightweight_tiny():
    """B2 rod in bending: hollowing outward raises I, so a lighter design meeting both requirements exists."""
    out = _out()
    optimise.run(os.path.join(GOLD, "b2_slender_lw.json"), {"output_dir": out, "report": {"enabled": True}})
    rd = os.path.join(out, "B2_slender_lw")
    info = _check_lightweight(rd)
    print("lightweight B2:", info["decision"], info["lightweight"]["evaluations"])
    assert info["decision"]["accepted"]
    _check_modes(rd, info)


def _check_modes(rd, info):
    """Modes written by the run (PLAN §12 B1), the report pages, and the rebuild from the run directory."""
    for f in ("modes.json", "modes.npz", "plots/08a_buckling_modes.png", "plots/08_capacity_modes.png", "report.pdf"):
        assert os.path.isfile(os.path.join(rd, f)), f
    J = json.load(open(os.path.join(rd, "modes.json")))
    assert J["consistent"], J
    sol = J["designs"]["solid"]
    # solid: no cavity, so the energy tag (PLAN §12 B1 v1) is global for every mode. The distortion tag (v2,
    # dshell/modetag.py) fits one rigid motion per joint, so a coarse solid's joint bending can read "local"
    # (tiny case modes 2-3; the study solids give D 0.01-0.05): open question for Owen (STATUS).
    assert len(sol["modes"]) == 3 and all(m["tag_energy"] == "global" for m in sol["modes"]) and sol["cavity_mm3"] == 0.0
    lams = [m["lam"] for m in sol["modes"]]
    assert lams == sorted(lams)
    S = json.load(open(os.path.join(rd, "summary.json")))
    cf = S["constraints (final design)"]
    assert cf["lambda1/lambda* (opt grid)"] is not None and cf["first-mode tag"] in ("global", "local", "global + BC",
                                                                                     "local + BC")
    assert "baseline (solid)" not in S                          # heuristic capacities only as the diagnostic table
    assert not os.path.isfile(os.path.join(rd, "plots", "report_log.txt")), open(os.path.join(rd, "plots", "report_log.txt")).read()
    # rebuild from the run directory: lambda1 to 1e-3 of the run's and the same final design volume
    r = subprocess.run([sys.executable, "-m", "dshell", "modes", rd, "--force"], cwd=ROOT, capture_output=True, text=True)
    print(r.stdout[-1500:], r.stderr[-1500:])
    assert r.returncode == 0
    J2 = json.load(open(os.path.join(rd, "modes.json")))
    for k in ("solid", "final"):
        assert J2["designs"][k]["lam1_rel_diff"] <= 1e-3, (k, J2["designs"][k])
        assert abs(J2["designs"][k]["lam1"] - J["designs"][k]["lam1"]) <= 1e-6 * J["designs"][k]["lam1"]
    assert abs(J2["designs"]["final"]["V_ratio"] - info["lightweight"]["selected"]["V_ratio"]) < 1e-9
    r = subprocess.run([sys.executable, "-m", "dshell", "report", rd], cwd=ROOT, capture_output=True, text=True)
    assert r.returncode == 0, r.stderr[-1500:]


def test_lightweight_stays_solid():
    """B3 column in compression: c = F L / (E A) needs the solid's area, so no lighter design meets c <= c*/(1+m)."""
    out = _out()
    optimise.run(os.path.join(GOLD, "b3_column_lw.json"), {"output_dir": out, "report": {"enabled": False}})
    info = _check_lightweight(os.path.join(out, "B3_column_lw"))
    print("lightweight B3:", info["decision"])
    assert not info["decision"]["accepted"] and info["decision"]["reason"]
    assert abs(info["lightweight"]["reference"]["lam1_0"] * 50.0 / (3.14159265 ** 2 * 1760.0 * 3.14159265 * 5 ** 4 / 4
                                                                     / (4 * 100.0 ** 2)) - 1) < 0.05   # Euler, clamped-free


def test_uniform_tiny():
    out = _out()
    optimise.run(os.path.join(GOLD, "b2_slender_lw.json"), {"output_dir": out, "name": "B2_slender_uniform",
                                                           "search": {"mode": "uniform", "max_fe_evaluations": None},
                                                           "report": {"enabled": False}})
    info = _check_lightweight(os.path.join(out, "B2_slender_uniform"))
    assert info["lightweight"]["evaluations"]["budget"] == 8
    assert all(r == 0 for r in [int(float(x["k"])) for x in csv.DictReader(open(os.path.join(out, "B2_slender_uniform",
                                                                                            "evaluations.csv")))])


def test_constant_mass_guard():
    gold = os.path.join(ROOT, "runs_dshell", "LWR_golden", "B3_column_cm")
    if not os.path.isfile(os.path.join(gold, "run_info.json")):
        print("golden missing: skipped")
        return
    out = _out()
    optimise.run(os.path.join(GOLD, "b3_column_cm.json"), {"output_dir": out, "name": "B3_column_cm_new"})
    r = subprocess.run([sys.executable, os.path.join(ROOT, "tests", "dshell", "compare_runs.py"), gold,
                        os.path.join(out, "B3_column_cm_new"), "--rtol", "1e-6"], capture_output=True, text=True)
    print(r.stdout[:2000])
    assert r.returncode == 0, r.stdout
    # the constant_mass report still builds (heuristic capacity page, no mode page)
    rd = os.path.join(out, "B3_column_cm_new")
    r = subprocess.run([sys.executable, "-m", "dshell", "report", rd], cwd=ROOT, capture_output=True, text=True)
    assert r.returncode == 0, r.stderr[-1500:]
    S = json.load(open(os.path.join(rd, "summary.json")))
    assert "baseline (solid)" in S and "constraints (final design)" not in S
    assert os.path.isfile(os.path.join(rd, "plots", "08_capacity_modes.png"))
    assert not os.path.isfile(os.path.join(rd, "plots", "08a_buckling_modes.png"))
    lg = os.path.join(rd, "plots", "report_log.txt")
    print(open(lg).read() if os.path.isfile(lg) else "report: no figure failures")
