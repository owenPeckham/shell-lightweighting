"""Buckling mode tags and the report page 'buckling_modes' (cshell.modes; docs/lightweighting/PLAN.md §11).

CPU: the classifier on synthetic energies, cavity / distance / BC masks, surface nodes, the report page from a synthetic
modes.npz. GPU: a short lightweight B3 run, finalise (which calls modes), λ1 of modes.json against summary.json (1e-3),
`python -m cshell modes` on the finished run, and the 12-page report with the page drawn.
"""
import csv
import json
import os
import re
from pathlib import Path

import numpy as np
import pytest

from cshell import config, modes, report

ROOT = Path(__file__).resolve().parents[2]
B3 = str(ROOT / "examples/cshell/bench/B3_column.json")


# ---- CPU ----------------------------------------------------------------------------------------------------------
def test_classify_synthetic():
    U = np.array([10.0, 1.0, 1.0, 1.0])
    near_v = np.array([True, False, False, False])        # E_v = 10/13, V_v = 1/4 -> local
    near_b = np.array([False, False, False, True])        # 1/13 near clamps
    r = modes.classify(U, near_v, near_b)
    assert r["tag"] == "local" and not r["bc"] and r["label"] == "local"
    assert np.isclose(r["void_share"], 10 / 13) and np.isclose(r["vol_share"], 0.25) and np.isclose(r["bc_share"], 1 / 13)
    r = modes.classify(np.array([1.0, 1.0, 0.0, 0.0]), np.array([True, False, False, False]), near_b)
    assert r["tag"] == "global" and np.isclose(r["void_share"], 0.5)   # exactly 50 % is not > 50 %: global
    r = modes.classify(np.ones(4), np.array([True, True, True, False]), near_b)
    assert r["tag"] == "global"                              # E_v = V_v = 0.75: energy follows the material
    r = modes.classify(np.array([0.1, 0.1, 5.0, 5.0]), np.zeros(4, bool), np.array([False, False, True, True]))
    assert r["tag"] == "global" and r["bc"] and r["label"] == "global, BC" and r["bc_share"] > 0.98
    r = modes.classify(np.zeros(4), near_v, near_b)       # no energy: shares 0, global
    assert r["void_share"] == 0 and r["tag"] == "global"


def test_classify_thin_shell_and_concentration():
    """Revised rule: local iff E_v > 0.5 and E_v ≥ 1.5 V_v (V_v = ρ-weighted material share near voids)."""
    n = 100
    near = np.zeros(n, bool)
    near[:90] = True                                       # thin-walled shell: 90 % of the material near the cavity
    rho = np.ones(n)
    U = np.ones(n)                                         # energy spread like the material: E_v = 0.9
    r = modes.classify(U, near, np.zeros(n, bool), vol=rho)
    assert np.isclose(r["void_share"], 0.9) and np.isclose(r["vol_share"], 0.9) and r["tag"] == "global"
    near2 = np.zeros(n, bool)
    near2[:20] = True                                      # 20 % of the material near the void ...
    U2 = np.where(near2, 10.0, 0.5)                        # ... holds 200/240 = 83 % of the energy: local
    r = modes.classify(U2, near2, np.zeros(n, bool), vol=rho)
    assert np.isclose(r["vol_share"], 0.2) and r["void_share"] > 0.8 and r["tag"] == "local"
    assert np.isclose(r["concentration"], r["void_share"] / 0.2)
    U3 = np.where(near2, 1.0, 1.0 / 8.0)                   # E_v = 20/30 = 0.67, V_v = 0.2, but with ρ weights ...
    w = np.where(near2, 1.0, 0.1)                          # ... V_v = 20/28 = 0.71: 0.67 < 1.5·0.71 -> global
    r = modes.classify(U3, near2, np.zeros(n, bool), vol=w)
    assert r["void_share"] > 0.5 and np.isclose(r["vol_share"], 20 / 28) and r["tag"] == "global"
    assert modes.classify(U3, near2, np.zeros(n, bool))["tag"] == "local"   # equal volumes: V_v = 0.2


def test_masks():
    h = 0.4
    solid = np.ones((40, 10, 10))
    des = solid.copy()
    des[20:24, 3:7, 3:7] = 0.0                             # a cavity
    des[0, 0, 0] = 0.6                                     # partial loss below the threshold: not a cavity
    cav = modes.cavity_mask(des, solid)
    assert cav.sum() == 64 and not cav[0, 0, 0]
    near = modes.near_mask(cav, h, 3 * 1.2)
    # centre distance (20 - i) h - h/2 <= 3.6 mm  <=>  i >= 10.5 (and i <= 32.5 past the far face)
    assert near[20, 5, 5] and near[11, 5, 5] and not near[10, 5, 5] and near[32, 5, 5] and not near[33, 5, 5]
    assert not modes.near_mask(np.zeros((4, 4, 4), bool), h, 3.6).any()     # solid: no cavity, all global
    fixed = np.zeros((21, 11, 11, 3), bool)
    fixed[0, :, :, :] = True                               # clamped face x = 0
    b = modes.bc_mask(fixed, h, 2.0)                       # nodes x <= 5 (2.0 mm) -> elements 0..5 (min-corner node)
    assert b.shape == (20, 10, 10) and b[:6].all() and not b[6:].any()
    sn = modes.surface_nodes(np.ones((3, 3, 3), bool))     # cube: all boundary nodes, no interior node
    assert len(sn) == 4 ** 3 - 2 ** 3


def _synthetic_modes(d, with_bc=False):
    rng = np.random.default_rng(0)
    P = rng.random((3000, 3)).astype(np.float32) * [30, 10, 10]
    z = dict(h_e=0.4, void_dist_mm=3.6, bc_dist_mm=2.0)
    J = dict(schema="cshell.modes/2", n=3, h_e=0.4, void_dist_mm=3.6, bc_dist_mm=2.0, eig_tol=1e-5,
             lam_star=3.0, lam1_ratio=1.1, check=dict(rel_lam1=1e-6, rel_lam1_0=2e-6, consistent=True))
    for c, tags in (("solid", ["global"] * 3), ("final", ["local", "global", "local"])):
        phi = rng.standard_normal((3, len(P), 3)).astype(np.float32)
        z.update({f"{c}_xyz": P, f"{c}_phi": phi, f"{c}_lam": np.array([3.0, 4.0, 5.0])})
        J[c] = dict(rows=[dict(j=j + 1, lam=3.0 + j, mu=1 / (3.0 + j), void_share=0.7 if t == "local" else 0.1,
                               vol_share=0.3, concentration=(0.7 if t == "local" else 0.1) / 0.3,
                               bc_share=0.6 if (with_bc and j == 0) else 0.0, tag=t, bc=with_bc and j == 0,
                               label=t + (", BC" if with_bc and j == 0 else "")) for j, t in enumerate(tags)])
    np.savez_compressed(os.path.join(d, "modes.npz"), **z)
    json.dump(J, open(os.path.join(d, "modes.json"), "w"))
    return J


def test_report_page_synthetic(tmp_path):
    d = str(tmp_path)
    json.dump({"name": "syn", "opt": {"objective": "lightweight", "J": 0.2, "c_ratio": 0.98, "lam1_ratio": 1.1,
                                      "lam1": 3.3, "lam1_0": 3.0, "c_star": 10.0, "lam_star": 3.0, "margin": 0.02,
                                      "c_star_mode": "relative", "lam_star_mode": "relative", "yield_factor": 2.0,
                                      "strength_factor": 3.0, "yield_factor0": 2.5, "strength_factor0": 3.5,
                                      "floors": {"c": True, "lam1": True}, "feasible": True}},
              open(tmp_path / "summary.json", "w"))
    R = report.Run(d)
    with pytest.raises(report.NA):                         # no modes.npz yet: 'not available'
        report.p_buckling_modes(R)
    _synthetic_modes(d, with_bc=True)
    R = report.Run(d)
    assert report.p_buckling_modes(R) is not None
    assert R.first_mode()["tag"] == "local, BC"
    assert report.p_capacity(R) is not None and report.p_summary(R) is not None
    pdf = report.write_report(d, verbose=False)
    assert len(re.findall(rb"/Type\s*/Page\b", open(pdf, "rb").read())) == len(report.PAGES) == 12
    assert os.path.isfile(tmp_path / "plots" / "06b_buckling_modes.png")
    log = tmp_path / "plots" / "report_log.txt"
    assert not log.exists() or "06b" not in log.read_text()


# ---- GPU ----------------------------------------------------------------------------------------------------------
@pytest.fixture(scope="module")
def lw_final(tmp_path_factory):
    from cshell.finalise import finalise
    from cshell.optimise import Context, Run
    cfg = config.load(B3, {"grid": {"phases": [{"h_e": 0.8, "h_g": 0.2}]}, "objective": {"type": "lightweight"},
                           "growth": {"quantiles": [0.5, 1.0], "max_iters_per_step": 5, "min_iters_per_step": 2}})
    out = tmp_path_factory.mktemp("lwm")
    json.dump(cfg, open(out / "config_used.json", "w"), indent=1)
    ctx = Context(cfg)
    r = Run(cfg, "solid", str(out)).run(ctx)
    json.dump(dict(start="solid", **r), open(out / "done_solid.json", "w"), default=float)
    S = finalise(str(out), ctx=ctx)
    return out, S


@pytest.mark.gpu
def test_finalise_writes_modes(lw_final):
    out, S = lw_final
    J = json.load(open(out / "modes.json"))
    ck = J["check"]
    print("modes check", ck, [r["label"] for r in J["final"]["rows"]], [r["label"] for r in J["solid"]["rows"]])
    assert ck["consistent"] and ck["rel_lam1"] <= 1e-3 and ck["rel_lam1_0"] <= 1e-3
    assert len(J["final"]["rows"]) == 3 and len(J["solid"]["rows"]) == 3
    assert all(r["tag"] == "global" for r in J["solid"]["rows"])       # the solid has no cavity
    lam = [r["lam"] for r in J["final"]["rows"]]
    assert lam == sorted(lam) and np.isclose(lam[0], S["opt"]["lam1"], rtol=1e-3)
    assert S["buckling_modes"]["tag"] in ("global", "local", "global, BC", "local, BC")
    assert "first buckling mode" in open(out / "summary.txt").read()
    z = np.load(out / "modes.npz")
    assert z["final_phi"].shape[0] == 3 and z["final_phi"].shape[1:] == z["final_xyz"].shape
    for c in ("solid", "final"):                         # energy shares sum to the K-normalised ½
        assert all(np.isclose(r["energy"], 0.5, rtol=1e-4) for r in J[c]["rows"])


@pytest.mark.gpu
def test_cli_modes_and_report(lw_final):
    from cshell import cli
    out, S = lw_final
    os.remove(out / "modes.npz")
    assert cli.main(["modes", str(out)]) == 0                # λ1 consistent with summary.json opt
    J = json.load(open(out / "modes.json"))
    assert J["check"]["rel_lam1"] <= 1e-3
    R = report.Run(str(out))
    assert report.p_buckling_modes(R) is not None
    pdf = report.write_report(str(out), verbose=False)
    assert len(re.findall(rb"/Type\s*/Page\b", open(pdf, "rb").read())) == 12
    log = out / "plots" / "report_log.txt"
    assert not log.exists() or "06b" not in log.read_text()


def test_elem_mean_and_distortion_setup_fallback():
    """Element mean of a linear nodal field = the field at the element centre; no segmentation -> None (energy tag)."""
    ns = (4, 3, 5)
    ijk = np.stack(np.unravel_index(np.arange(int(np.prod(ns))), ns), 1).astype(float)
    nd = np.arange(int(np.prod(ns)))
    phi = np.stack([ijk[:, 0] + 2 * ijk[:, 2], -ijk[:, 1], 0.5 * ijk[:, 0]], 1)
    es = tuple(n - 1 for n in ns)
    ed = np.arange(int(np.prod(es)))
    c = np.stack(np.unravel_index(ed, es), 1) + 0.5
    want = np.stack([c[:, 0] + 2 * c[:, 2], -c[:, 1], 0.5 * c[:, 0]], 1)
    assert np.allclose(modes.elem_mean(phi, nd, ns, ed), want)
    os.environ.pop(modes.SEG_ENV, None)
    assert modes.distortion_setup(None, "X", c, 1.0, log=lambda m: None) is None
