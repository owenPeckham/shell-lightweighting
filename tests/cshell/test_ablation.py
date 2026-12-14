"""docs/lightweighting/PLAN.md §11 A2: cshell ablation switches design.uniform_wall and design.taper_mm.

CPU: taper length resolution and validation; UniformWall inverts the inset map (a = t exactly on open vertices with the
skirt and taper off) and its dξ/dt against central differences; MMA with one variable; on B3, taper_mm = null and
taper_mm = r_f reproduce the default design space exactly, taper_mm = 0 equals design.taper = false, and uniform_wall
gives d^hi = 0 and F = I.
GPU (B3, h_e 0.8 mm): central-difference checks of the reduced uniform-wall gradient ∂(V/V0)/∂t and ∂g/∂t (floor_K,
floor_L); a short uniform-wall lightweight run (growth quantiles [0.5, 1.0]) ending with one wall value, then finalise.
"""
import copy
import csv
import json
from pathlib import Path

import numpy as np
import pytest

from cshell import config
from cshell.design import (DesignSpace, IdentityFilter, UniformWall, closure_projection, design_vertex_fields,
                           inset_map, softplus)

ROOT = Path(__file__).resolve().parents[2]
B3 = str(ROOT / "examples/cshell/bench/B3_column.json")


# -- taper_mm ----------------------------------------------------------------------------------------------------------
def test_taper_width_resolution():
    from cshell.optimise import taper_width
    c = copy.deepcopy(config.DEFAULTS)
    assert c["design"]["taper_mm"] is None and c["design"]["uniform_wall"] is False
    assert taper_width(c, 3.0) == 3.0                                    # default: the filter radius
    c["design"]["taper"] = False
    assert taper_width(c, 3.0) == 0.0
    for L, w in ((0, 0.0), (0.0, 0.0), (1.5, 1.5), (6, 6.0)):           # explicit length overrides design.taper
        c["design"]["taper_mm"] = L
        assert taper_width(c, 3.0) == w


def test_validation():
    with pytest.raises(ValueError, match="taper_mm"):
        config.load(B3, {"design": {"taper_mm": -1}})
    with pytest.raises(ValueError, match="uniform_wall"):
        config.load(B3, {"design": {"uniform_wall": True}, "objective": {"type": "weighted"}})
    config.load(B3, {"design": {"uniform_wall": True, "taper_mm": 1.5}, "objective": {"type": "lightweight"}})


# -- UniformWall on a synthetic design space ---------------------------------------------------------------------------
def _ds(n=4000, seed=0):
    rng = np.random.default_rng(seed)
    r_ma = rng.uniform(0.8, 8.0, n)
    h_g, gam, v_min = 0.2, 0.75, 0.8
    a_hi = r_ma + gam * h_g
    passive = rng.random(n) < 0.05
    ds = DesignSpace(r_ma=r_ma, a_hi=a_hi, d_hi=np.zeros(n), area=np.ones(n), passive=passive, filt=IdentityFilter(),
                     t_min=1.2, v_min=v_min, b_v=0.0, b_o=0.0, soft_w=0.1, closure_xi=0.9, closure_band=0.1)
    ds.a_cl = a_hi + rng.uniform(0.0, 2.0, n)                          # closed_raw_depth: a_cl ≥ a_hi
    ds.a_top = np.minimum(r_ma - 0.5 * v_min, a_hi)                    # void_min_open
    return ds


@pytest.mark.parametrize("t", [1.2, 1.5, 2.7, 4.0, 7.5, 50.0])
def test_uniform_wall_is_t(t):
    ds = _ds()
    uw = UniformWall(ds)
    U = ~ds.passive
    t = float(np.clip(t, uw.t_lo, uw.t_hi))
    xa, dx = uw.xi_a(t, U)
    f = design_vertex_fields(np, ds, np.zeros(len(xa)), xa)
    a, xt = f["a"], f["xt_a"]
    closed = xt >= ds.closure_xi
    assert np.all(f["d"] == 0.0)
    assert np.array_equal(closed[U], t >= ds.a_cl[U])                  # closes exactly where t reaches a_cl
    np.testing.assert_allclose(a[U & ~closed], t, rtol=0, atol=1e-9)   # the wall is t on every open vertex
    np.testing.assert_allclose(a[closed], ds.a_cl[closed], rtol=0, atol=1e-12)
    assert np.all(closed[~U]) and np.all(dx[~U] == 0)
    print(f"t {t}: open {(U & ~closed).mean():.3f}")


def test_uniform_wall_dxdt_fd():
    ds = _ds(seed=1)
    uw = UniformWall(ds)
    U = ~ds.passive
    t, h = 3.3, 1e-6
    _, dx = uw.xi_a(t, U)
    fd = (uw.xi_a(t + h, U)[0] - uw.xi_a(t - h, U)[0]) / (2 * h)
    ok = U & (dx > 0) & (np.abs(t - ds.a_cl) > 1e-3)
    rel = np.abs(fd[ok] - dx[ok]) / np.abs(dx[ok])
    print("dξ/dt rel err: median", np.median(rel), "max", rel.max())
    assert np.median(rel) < 1e-6 and np.quantile(rel, 0.99) < 1e-3
    # chain: Σ_U ∂a/∂ξ̃ dξ/dt = 1 on open vertices (τ = 1, no skirt)
    xa, dx = uw.xi_a(t, U)
    xh, dxh = closure_projection(np, xa, ds.closure_xi)
    _, _, dadxt = inset_map(np, ds, xa, xh, dxh, uw.a_lo)
    op = U & (t < ds.a_cl) & (t > uw.t_lo)
    np.testing.assert_allclose((dadxt * dx)[op], 1.0, rtol=1e-8)
    assert uw.s_of(uw.t_of([0.37])) == pytest.approx(0.37)
    assert uw.t_lo == pytest.approx(softplus(np, np.array([1.2]), 0.1)[0][0])


def test_mma_one_variable():
    from cshell.mma import MMA
    opt = MMA(1, 1, move=0.1, con_scale=1.0)
    x = np.array([0.9])
    for _ in range(60):                                                 # min x s.t. 0.3 − x ≤ 0
        x = opt.step(x, float(x[0]), np.array([1.0]), np.array([0.3 - x[0]]), np.array([[-1.0]]))
    assert x.shape == (1,) and abs(x[0] - 0.3) < 1e-3


# -- B3 design space ---------------------------------------------------------------------------------------------------
def _cfg(design=None, extra=None):
    o = {"grid": {"phases": [{"h_e": 0.8, "h_g": 0.2}]}, "objective": {"type": "lightweight"}}
    if design:
        o["design"] = design
    o.update(extra or {})
    return config.load(B3, o)


@pytest.fixture(scope="module")
def b3ctx():
    from cshell.optimise import Context
    return Context(_cfg())


def _ds_of(ctx, cfg, H=None):
    from cshell.optimise import design_space
    ctx.cfg = cfg
    return design_space(ctx, 0, 4.0, H)


def test_taper_mm_design_space(b3ctx):
    from cshell.optimise import taper_weight
    ctx = b3ctx
    cfg0 = ctx.cfg
    try:
        nv = ctx.surf.n_vertices
        x = ctx.surf.V[:, 0]
        H = x < np.quantile(x, 0.6)                                      # a contiguous hollow-allowed region
        ref, info = _ds_of(ctx, _cfg(), H)
        r_f = info["r_f"]
        for L in (None, r_f):                                           # null and L = r_f: the default, exactly
            ds, _ = _ds_of(ctx, _cfg({"taper_mm": L}), H)
            assert np.array_equal(ds.taper_a, ref.taper_a) and np.array_equal(ds.taper_d, ref.taper_d)
        hard, _ = _ds_of(ctx, _cfg({"taper": False}), H)
        z, _ = _ds_of(ctx, _cfg({"taper_mm": 0}), H)                    # 0 = design.taper false
        assert z.taper_d is None and hard.taper_d is None and np.array_equal(z.taper_a, hard.taper_a)
        assert set(np.unique(z.taper_a)) <= {0.0, 1.0}
        s, inf = _ds_of(ctx, _cfg({"taper_mm": 1.5}), H)
        assert inf["taper_w"] == 1.5
        np.testing.assert_array_equal(s.taper_d, taper_weight(inf["dist_passive"], 1.5))
        ramp = lambda ta: int(((ta > 0) & (ta < 1)).sum())
        assert 0 < ramp(s.taper_a) < ramp(ref.taper_a)                  # a shorter ramp than r_f = 4 mm
        u, _ = _ds_of(ctx, _cfg({"uniform_wall": True}), H)
        assert np.all(u.d_hi == 0) and isinstance(u.filt, IdentityFilter)
        assert np.array_equal(u.taper_a, ref.taper_a)
    finally:
        ctx.cfg = cfg0


# -- GPU: reduced gradient and a short run ----------------------------------------------------------------------------
def _np(a):
    return np.asarray(a.get() if hasattr(a, "get") else a, float)


@pytest.fixture(scope="module")
def uw_model():
    from cshell.optimise import Context, PhaseModel
    cfg = _cfg({"uniform_wall": True}, {"capacity": {"eig_tol": 1e-9}})
    ctx = Context(cfg)
    m = PhaseModel(ctx, 0, 4.0)
    uw = UniformWall(m.ds)
    U = m.active_mask()[ctx.surf.n_vertices:]
    yield ctx, m, uw, U
    m.release()


def _reduce(m, uw, U, t, g_full):
    nv = len(U)
    _, dx = uw.xi_a(t, U)
    return float(np.asarray(g_full)[nv:] @ dx)                          # ∂/∂t (mm⁻¹)


@pytest.mark.gpu
def test_uniform_volume_gradient_fd(uw_model):
    ctx, m, uw, U = uw_model
    nv = ctx.surf.n_vertices
    t = 0.5 * (uw.t_lo + uw.start_t())

    def xi(t):
        return np.concatenate([np.zeros(nv), uw.xi_a(t, U)[0]])

    def f(t):
        x = xi(t)
        return m.dm.volume(m.dm.forward(x[:nv], x[nv:], as_built=False)) / m.V0
    x = xi(t)
    gd, ga = m.dm.volume_grad(m.dm.forward(x[:nv], x[nv:], as_built=False))
    an = _reduce(m, uw, U, t, np.concatenate([gd, ga])) / m.V0
    errs = []
    for h in (3e-2, 1e-2, 3e-3, 1e-3):
        fd = (f(t + h) - f(t - h)) / (2 * h)
        errs.append(abs(fd - an) / abs(an))
    print(f"t {t:.4f} V/V0 {f(t):.4f} dV/dt analytic {an:.6e} rel errors {errs}")
    assert an > 0 and min(errs) < 1e-3


@pytest.mark.gpu
@pytest.mark.parametrize("name", ["floor_K", "floor_L"])
def test_uniform_constraint_gradient_fd(uw_model, name):
    ctx, m, uw, U = uw_model
    nv = ctx.surf.n_vertices
    t = 0.5 * (uw.t_lo + uw.start_t())
    st = m.settings(1.0)
    base = dict(m.baseline(st), lam_gamma=0.93)

    def ev(t):
        x = np.concatenate([np.zeros(nv), uw.xi_a(t, U)[0]])
        s = m.dm.forward(x[:nv], x[nv:], as_built=True)
        return m.fe_eval(_np(m.dm.rho(s)), st, base, base["c"]), s
    out, s = ev(t)
    cx = m.dm.cxp
    g_rho = cx.zeros(m.disc.n_elem)
    g_rho[cx.asarray(m.grid_fe.elem_dense)] = cx.asarray(out["dg"][name])
    gd, ga = m.dm.pull_rho_hat(s, g_rho)
    an = _reduce(m, uw, U, t, np.concatenate([_np(gd), _np(ga)]))
    errs = []
    for h in (3e-2, 1e-2, 3e-3):
        fd = (ev(t + h)[0]["g"][name] - ev(t - h)[0]["g"][name]) / (2 * h)
        errs.append(abs(fd - an) / abs(an))
    print(f"{name}: t {t:.4f} g {out['g'][name]:+.5f} dg/dt analytic {an:.6e} rel errors {errs}")
    assert abs(an) > 0 and min(errs) < 1e-3


@pytest.fixture(scope="module")
def uw_run(tmp_path_factory):
    from cshell.optimise import Context, Run
    # absolute requirements below the solid (C0 1.80 N·mm, λ1,0 4.39 on this grid): with d = 0 the uniform wall can
    # never be stiffer than the solid, so the relative c* = C0 with margin m > 0 is infeasible for every t
    cfg = _cfg({"uniform_wall": True}, {"growth": {"quantiles": [0.5, 1.0], "max_iters_per_step": 4,
                                                   "min_iters_per_step": 2},
                                        "requirements": {"c_star_Nmm": 2.25, "lambda_star": 3.5}})
    ctx = Context(cfg)
    out = tmp_path_factory.mktemp("uw")
    json.dump(cfg, open(out / "config_used.json", "w"), indent=1)
    res = Run(cfg, "solid", str(out)).run(ctx)
    with open(out / "history.csv") as f:
        hist = list(csv.DictReader(f))
    return ctx, cfg, out, res, hist


@pytest.mark.gpu
def test_uniform_run_single_wall(uw_run):
    from cshell.optimise import load_design, vertex_fields
    ctx, cfg, out, res, hist = uw_run
    wt = np.array([float(r["wall_t"]) for r in hist])
    vv = np.array([float(r["V_V0"]) for r in hist])
    print("wall t", wt.round(4).tolist(), "V/V0", vv.round(4).tolist(),
          "g_max", [round(float(r["g_max"]), 4) for r in hist])
    assert np.all(np.isfinite(wt)) and np.all(np.isfinite(vv)) and vv.min() < 0.99
    z = np.load(sorted(out.glob("design_solid_phase*.npz"))[-1])
    t = float(z["wall_t"])
    D = load_design(str(out))
    f = vertex_fields(ctx, D["xi"], hollow=D["hollow"])
    assert np.all(f["d"] == 0)
    U = ~f["passive"] & f["hollow_allowed"]
    open_ = U & (f["xt_a"] < f["closure_xi"]) & (f["tau_a"] == 1.0)
    void = open_ & (f["a"] < ctx.r_ma)                                  # open with a void: the wall is t
    dev = np.abs(f["a"][void] - t)
    print(f"t {t:.4f}: open-with-void vertices {void.sum()}, |a − t| median {np.median(dev):.2e}, "
          f"95% {np.quantile(dev, 0.95):.2e} (closure skirt)")
    assert void.sum() > 0 and np.median(dev) < 1e-3
    assert np.all(f["a"][open_] >= t - 1e-9)                            # the skirt only raises a towards closed


@pytest.mark.gpu
def test_uniform_run_finalise(uw_run):
    from cshell import finalise as fin
    ctx, cfg, out, res, hist = uw_run
    S = fin.finalise(str(out), ctx=ctx, report=False)
    print(json.dumps({k: S[k] for k in list(S)[:30] if not isinstance(S[k], (dict, list))}, default=str)[:1500])
    assert (out / "summary.json").exists()
    print("decision", S["decision"], "export", S["export"])
    assert S["export"]["ok"] and S["export"]["watertight"]          # d = 0: no outward lever, δ = 0 (export.py)
    assert "mass correction" not in str(S["decision"]) and abs(S["mass"]["error"]) < 2e-3
