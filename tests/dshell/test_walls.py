"""
Per-region walls (PLAN_lightweighting §13 C1):
    python -m pytest tests/dshell/test_walls.py -q -s          (~5-10 min on one CPU socket; dshell/cluster/cpu_test.sh)

- the wall weights reproduce the shared wall: sum_r w_r = 1 - theta
- ramp cells: for fe_factor 1 they equal the fine fractions
- exact gradients of V, ln c and ln lambda1 w.r.t. s_r against central finite differences (< 1e-3 relative, at the
  best of three steps, for the 3 regions with the largest |gradient| of each quantity; components below 1e-2 of the
  largest are measured against that 1e-2 level; the response is piecewise smooth, kinks where cells reach vf = 0 or 1), on the L-bracket at a
  coarse grid (SDF 0.8 mm, FE 1.6 mm), k = 0 (every non-mount region hollow), solver tolerances fe.tol 1e-9 (AMG-PCG stalls near 1e-12), buckling 1e-9;
  also the p-norm aggregate gradient (forced with aggregate_ratio = 10) against FD of -ln mu~
- a tiny lightweight run of the L-bracket (coarse grids, small budgets) in both wall modes
Outputs go to $DSHELL_TEST_OUT (default runs_dshell/LWR_tests, else a temporary directory).
"""
import json
import os
import sys
import tempfile

import numpy as np

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, ROOT)
from dshell import config as config_mod, optimise, sensitivity  # noqa: E402
from dshell.lightweight import Lightweight  # noqa: E402

LB = os.path.join(ROOT, "examples", "dshell", "l_bracket.json")
COARSE = {"grid": {"sdf_mm": 0.8, "fe_factor": 2}, "check": {"fe_factor": 1}, "report": {"enabled": False, "modes": False},
          "export": {"step": False}, "verbose": False}


_OUT_DIR = []


def _out():
    """Output directory, created once per session (a fresh mkdtemp on every call lost the run's outputs)."""
    if not _OUT_DIR:
        d = os.environ.get("DSHELL_TEST_OUT") or (os.path.join(ROOT, "runs_dshell", "LWR_tests")
                                                  if os.path.isdir(os.path.join(ROOT, "runs_dshell")) else tempfile.mkdtemp())
        os.makedirs(d, exist_ok=True)
        _OUT_DIR.append(d)
    return _OUT_DIR[0]


_SETUP = {}


def _setup(extra=None):
    key = json.dumps(extra or {}, sort_keys=True)
    if key not in _SETUP:
        ov = config_mod._merge(COARSE, {"output_dir": _out(), "name": "LB_walls_fd", "fe": {"tol": 1e-9},
                                        "buckling": {"tol": 1e-9, "maxiter": 1500}})
        ov = config_mod._merge(ov, extra or {})
        cfg = config_mod.load(LB, ov)
        r = optimise.Run(cfg)
        open(os.path.join(r.out, "run_log.txt"), "w").close()
        r.setup()
        r.order = list(r.candidates)
        lw = Lightweight(r)
        lw.warm_opt = None
        _SETUP[key] = (r, lw)
    return _SETUP[key]


def _eval(r, lw, k, walls, grads=False):
    d = lw.design(k, float(np.median(list(walls.values()))), walls=walls)
    met = r.analyse(d, "fd", buckle=True, keep_state=grads)
    out = dict(V=d["volume"], c=met["compliance"], lam=met["lam1"], mu=np.array(met["buckling"]["mu"]),
               n_cells=met["n_cells"], conv=met["buckling"]["converged"],
               static_conv=met["converged"])
    if grads:
        st, warm = met.pop("_state"), met.pop("_warm")
        out["g"] = lw.gradients(k, d, met, st, warm)
    return out


def _walls(lw, k, seed=0):
    hollow = lw.fields(k)[3]
    rng = np.random.default_rng(seed)
    return {i: float(x) for i, x in zip(hollow, rng.uniform(1.5, 2.5, len(hollow)))}


def test_weights_identity_and_ramp():
    r, lw = _setup()
    th, _, _, hollow = lw.fields(0)
    W = lw.weights(0)
    err = np.max(np.abs(r.grid.offset_active(W, np.ones(len(hollow))) - (1 - th)))
    print("sum w_r vs 1 - theta:", err, "hollow regions", len(hollow))
    assert err < 1e-5 and len(hollow) >= 3
    d = lw.design(0, 1.7)
    psi = r.grid.full_psi(d["psi_a"])
    a, _, _ = r.grid.fe_fractions(psi, 1)
    b, _, _ = r.grid.fe_fractions_ramp(psi, 1)
    assert np.max(np.abs(a - b)) < 1e-6, np.max(np.abs(a - b))
    # shared wall = per-region with every wall equal
    dw = lw.design(0, 1.7, walls={i: 1.7 for i in hollow})
    assert abs(dw["volume"] - d["volume"]) <= 1e-6 * d["volume"]


def _fd_check(extra, quantities, top=3, deltas=(1e-2, 1e-3, 1e-4)):
    r, lw = _setup(extra)
    k = 0
    walls = _walls(lw, k)
    hollow = lw.fields(k)[3]
    base = _eval(r, lw, k, walls, grads=True)
    assert base["conv"] and base["static_conv"]
    g = base["g"]
    print("aggregate:", g["info"]["aggregate"], "modes", g["info"]["n_modes"], "lams", g["info"].get("lams"))
    gq = dict(V=g["dV"], lnc=g["dlnc"], lnlam=g["dlnlam"], lnmut=g["dlnlam"])
    tops = {q: [int(j) for j in np.argsort(-np.abs(gq[q]))[:top]] for q in quantities}
    order = []                    # the `top` regions with the largest |gradient| of each quantity (each checked there)
    for q in quantities:
        order += [j for j in tops[q] if j not in order]
    worst = {}
    for j in order:
        rid = hollow[j]
        best = {q: np.inf for q in quantities}
        for dl in deltas:
            vals = []
            for sgn in (+1, -1):
                w = dict(walls)
                w[rid] = walls[rid] + sgn * dl
                vals.append(_eval(r, lw, k, w))
            p, m = vals
            assert p["static_conv"] and m["static_conv"] and p["conv"] and m["conv"]
            fd = dict(V=(p["V"] - m["V"]) / (2 * dl), lnc=(np.log(p["c"]) - np.log(m["c"])) / (2 * dl),
                      lnlam=(np.log(p["lam"]) - np.log(m["lam"])) / (2 * dl))
            mut = lambda mu: np.sum(mu[mu > 0] ** 8) ** (1 / 8)
            fd["lnmut"] = -(np.log(mut(p["mu"])) - np.log(mut(m["mu"]))) / (2 * dl)
            ex = dict(V=g["dV"][j], lnc=g["dlnc"][j], lnlam=g["dlnlam"][j], lnmut=g["dlnlam"][j])
            for q in quantities:
                # relative error; components far below the gradient's largest entry are measured against 1e-2 of it
                # (their FD difference sinks below the solver and kink noise)
                e = abs(fd[q] - ex[q]) / max(abs(ex[q]), 1e-2 * float(np.max(np.abs(gq[q]))), 1e-30)
                best[q] = min(best[q], e)
                print(f"region {rid} delta {dl:g}: {q} exact {ex[q]:+.6e} FD {fd[q]:+.6e} rel err {e:.2e} "
                      f"(cells {p['n_cells']}/{m['n_cells']}/{base['n_cells']})")
        for q in quantities:
            if j in tops[q]:
                worst[q] = max(worst.get(q, 0.0), best[q])
    print("worst relative error (best step per region):", worst)
    return worst


def test_fd_exact_gradients():
    worst = _fd_check({}, ("V", "lnc", "lnlam"))
    assert all(v < 1e-3 for v in worst.values()), worst


def test_fd_aggregate_gradient(monkeypatch):
    """Aggregate over the whole block: every mode must be converged (LOBPCG converges mode 1 only, the trailing modes
    carry p-norm weights ~0.5 here), so the eigen-solve is the ARPACK/LU reference for this check."""
    from dshell import buckling

    def ref(Kff, Ksff, M=None, n_modes=6, **kw):
        out = buckling.reference_eigsh(Kff, Ksff, n_modes=n_modes)
        out["iterations"] = 0
        return out
    monkeypatch.setattr(buckling, "solve_lobpcg", ref)
    worst = _fd_check({"search": {"aggregate_ratio": 10.0}, "name": "LB_walls_fd_agg"}, ("lnmut",), top=3)
    assert worst["lnmut"] < 1e-3, worst


def _tiny(walls_mode):
    out = _out()
    name = f"LB_tiny_{walls_mode}"
    ov = config_mod._merge(COARSE, {"output_dir": out, "name": name, "report": {"enabled": True, "modes": True},
                                    "search": {"walls": walls_mode, "n_screen": 2, "n_refine": 1, "max_fe_evaluations": 6,
                                               "max_wall_iterations": 8}})
    optimise.run(LB, ov)
    rd = os.path.join(out, name)
    info = json.load(open(os.path.join(rd, "run_info.json")))
    lw = info["lightweight"]
    print(walls_mode, info["decision"], lw["evaluations"], lw["walls"])
    assert info["decision"]["reason"] and lw["walls"]["mode"] == walls_mode
    S = json.load(open(os.path.join(rd, "summary.json")))
    assert S["mass"]["solid_reference_check"]["status"] == "pass", S["mass"]
    assert "solid lambda_Y = sigma_y/sigma_bar" in S["strength (reported only, not a constraint)"]
    import csv
    regs = list(csv.DictReader(open(os.path.join(rd, "regions.csv"))))
    assert "wall_mm" in regs[0]
    if lw["accepted"]:
        sel = lw["selected"]
        assert sel["saving"] > 0 and sel["c_ratio"] <= 1 and sel["lam_ratio"] >= 1
        assert lw["check"]["attempts"][-1]["check_pass"]
    J = json.load(open(os.path.join(rd, "modes.json")))
    assert J["consistent"], J
    lg = os.path.join(rd, "plots", "report_log.txt")
    assert not os.path.isfile(lg), open(lg).read()
    return info


def test_tiny_per_region():
    info = _tiny("per_region")
    pk = info["lightweight"]["walls"]["per_k"]
    assert pk and pk[0]["evaluations"] >= 2
    if info["lightweight"]["selected"] and info["lightweight"]["selected"].get("walls"):
        assert os.path.isfile(os.path.join(_out(), "LB_tiny_per_region", "plots", "11a_walls_per_region.png"))


def test_tiny_shared():
    info = _tiny("shared")
    assert not info["lightweight"]["walls"]["per_k"]
