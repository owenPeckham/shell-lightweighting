"""docs/lightweighting/PLAN.md §3.4-3.5: lightweight mode at the requirements c ≤ c*/(1+m), λ1 ≥ (1+m)λ*.

CPU: defaults (DfAM off, resolution floor), requirement references (relative / absolute), constraint set.
GPU: on B3 (h_e 0.8 mm), central-difference directional checks of the two constraint gradients (λ1 p-norm with γ held
fixed, compliance ratio), and γ = μ1/μ̃ making the constraint read exactly ln(1+m) − ln(λ1/λ*).
"""
import copy
import dataclasses
from pathlib import Path

import numpy as np
import pytest

from cshell import config

ROOT = Path(__file__).resolve().parents[2]
B3 = str(ROOT / "examples/cshell/bench/B3_column.json")


def test_defaults_dfam_off_and_requirements():
    D = config.DEFAULTS
    M = D["manufacturing"]
    assert M["t_min_mm"] == 1.2 and M["wall_bias_mm"] == 0.0 and M["outer_bias_mm"] == 0.0   # resolution floor
    assert M["void_min_mm"] == 0.8 and M["void_min_mm3"] == 0.5
    assert D["design"]["keep_out"] == [] and D["export"]["escape_holes"] is False
    assert D["requirements"] == dict(margin=0.02, c_star_Nmm=None, lambda_star=None, lambda1_damping=0.5,
                                     capacity="lambda1")
    assert D["material"]["yield_MPa"] == 36.6 and D["material"]["uts_MPa"] == 48.3
    assert config.floors(D) == (1.02, 1.02)


def test_requirement_refs():
    c = copy.deepcopy(config.DEFAULTS)
    r = config.requirement_refs(c, 150.0, 0.25)
    assert r == dict(c_star=150.0, lam_star=4.0, c_star_mode="relative", lam_star_mode="relative")
    c["requirements"].update(c_star_Nmm=159.76, lambda_star=3.19)
    r = config.requirement_refs(c, 150.0, 0.25)
    assert r == dict(c_star=159.76, lam_star=3.19, c_star_mode="absolute", lam_star_mode="absolute")
    c["requirements"]["margin"] = 0.05
    assert config.floors(c) == (1.05, 1.05)


def _cfg():
    return config.load(B3, {"grid": {"phases": [{"h_e": 0.8, "h_g": 0.2}]}, "objective": {"type": "lightweight"},
                            "capacity": {"eig_tol": 1e-9}})


@pytest.fixture(scope="module")
def model():
    from cshell.optimise import Context, PhaseModel
    ctx = Context(_cfg())
    m = PhaseModel(ctx, 0, 4.0)
    nv = ctx.surf.n_vertices
    xi = np.concatenate([np.full(nv, 0.4), np.full(nv, 0.3)])          # a hollow, partly filled design
    rho = m.dm.rho(m.dm.forward(xi[:nv], xi[nv:], as_built=True))
    rho = np.asarray(rho.get() if hasattr(rho, "get") else rho, float)
    st = m.settings(1.0)
    base = m.baseline(st)
    yield m, st, base, rho
    m.release()


@pytest.mark.gpu
def test_baseline_refs_relative(model):
    m, st, base, rho = model
    assert st.constraints == ("floor_K", "floor_L")
    assert base["c_star"] == base["C0"] and base["lam_star"] == pytest.approx(1 / base["mu1_0"])
    assert base["mu1_0"] <= base["mu0"] * (1 + 1e-12)                   # μ̃ ≥ μ1 (p-norm over the retained modes)
    assert 0 < base["lam_gamma0"] <= 1


@pytest.mark.gpu
@pytest.mark.parametrize("name", ["floor_L", "floor_K"])
def test_constraint_gradient_fd(model, name):
    m, st, base, rho = model
    b = dict(base, lam_gamma=0.93)                                       # any fixed γ: it is a constant in g
    # smooth direction on the material elements only (the active set does not change)
    es = m.grid_fe.elem_shape                                            # ρ is the flat dense element box
    x = (np.indices(es)[0] / es[0]).reshape(-1)
    rng = np.random.default_rng(3)
    d = 0.05 * np.sin(np.pi * x) * (1 + 0.2 * rng.standard_normal(x.size)) * (rho > 0.05)

    def g(r):
        out = m.fe_eval(r, st, b, base["c"])
        return out["g"][name], out
    g0, out0 = g(rho)
    da = m.grid_fe.gather_elems(d)
    pred = float(out0["dg"][name] @ ((1 - m.disc.rho_min) * da))
    errs = []
    for h in (0.3, 0.1):
        fd = (g(rho + h * d)[0] - g(rho - h * d)[0]) / (2 * h)
        errs.append(abs(fd / pred - 1))
    print(name, "pred", pred, "rel errors", errs)
    assert min(errs) < 1e-3


@pytest.mark.gpu
def test_gamma_makes_constraint_exact(model):
    m, st, base, rho = model
    out = m.fe_eval(rho, st, dict(base, lam_gamma=1.0), base["c"])
    gam = out["mu1"] / out["mu_tilde"]
    out = m.fe_eval(rho, st, dict(base, lam_gamma=gam), base["c"])
    assert out["g"]["floor_L"] == pytest.approx(np.log(1.02) - np.log(out["lam1_ratio"]), abs=1e-9)
    assert out["g"]["floor_K"] == pytest.approx(np.log(out["c_ratio"]) + np.log(1.02), abs=1e-12)
    ab = dict(base, c_star=2 * base["C0"], lam_star=0.5 * base["lam_star"], lam_gamma=gam)   # absolute references
    o2 = m.fe_eval(rho, st, ab, base["c"])
    assert o2["c_ratio"] == pytest.approx(out["c_ratio"] / 2) and o2["lam1_ratio"] == pytest.approx(2 * out["lam1_ratio"])


def test_capacity_mode_P_constraints():
    """requirements.capacity = "P": PR #4's P/P0 constraint in place of λ1 (comparison runs only)."""
    from types import SimpleNamespace
    from cshell.optimise import PhaseModel
    c = copy.deepcopy(config.DEFAULTS)
    st = PhaseModel.settings(SimpleNamespace(ctx=SimpleNamespace(cfg=c), phase=0), 0.0)
    assert st.constraints == ("floor_K", "floor_L")
    c["requirements"]["capacity"] = "P"
    st = PhaseModel.settings(SimpleNamespace(ctx=SimpleNamespace(cfg=c), phase=0), 0.0)
    assert st.constraints == ("floor_K", "floor_P") and st.w_P > 0 and st.buckling


def test_solid_mass_check():
    c = copy.deepcopy(config.DEFAULTS)
    c["name"] = "MBB"
    r = config.solid_mass_check(c, 88.64)
    assert r["ok"] and r["reference_g"] == 88.8 and abs(r["rel_error"] + 0.0018) < 1e-4
    assert not config.solid_mass_check(c, 85.0)["ok"]                 # −4.3 % > 1 %
    c["name"] = "B3_column"
    assert config.solid_mass_check(c, 10.0) is None                    # no reference: not checked
