"""docs/lightweighting/PLAN.md §11 A2: cshell ablation switches design.uniform_wall and design.taper_mm.

CPU: taper length resolution and validation; UniformWall (d_u, a_u): d = min(d_u, d^hi), a = a_u exactly on open
vertices (skirt and taper off), its Jacobian ∂ξ/∂(d_u, a_u) against central differences; MMA with two variables; on B3, taper_mm = null and
taper_mm = r_f reproduce the default design space exactly, taper_mm = 0 equals design.taper = false, and uniform_wall
gives d^hi = 0 and F = I.
GPU (B3, h_e 0.8 mm): central-difference checks of the reduced uniform-wall gradient of V/V0, floor_K and floor_L
w.r.t. d_u and a_u; a short uniform-wall lightweight run (growth quantiles [0.5, 1.0]) ending with one (d_u, a_u),
then finalise.
"""
import copy
import csv
import json
from pathlib import Path

import numpy as np
import pytest

from cshell import config
from cshell.design import DesignSpace, IdentityFilter, UniformWall, design_vertex_fields, softplus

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
    d_hi = np.where(rng.random(n) < 0.1, 0.0, rng.uniform(0.2, 4.0, n))   # some clearance-limited vertices
    ds = DesignSpace(r_ma=r_ma, a_hi=a_hi, d_hi=d_hi, area=np.ones(n), passive=passive, filt=IdentityFilter(),
                     t_min=1.2, v_min=v_min, b_v=0.0, b_o=0.0, soft_w=0.1, closure_xi=0.9, closure_band=0.1)
    ds.a_cl = a_hi + rng.uniform(0.0, 2.0, n)                          # closed_raw_depth: a_cl ≥ a_hi
    ds.a_top = np.minimum(r_ma - 0.5 * v_min, a_hi)                    # void_min_open
    return ds


@pytest.mark.parametrize("w", [(0.0, 1.5), (0.0, 4.0), (1.0, 2.7), (2.5, 0.0), (2.5, 0.3), (3.0, 7.5), (1.0, 50.0)])
def test_uniform_wall_fields(w):
    ds = _ds()
    uw = UniformWall(ds)
    U = ~ds.passive
    w = uw.from_s(uw.to_s(w))
    x, J = uw.fields(w, U)
    nv = len(U)
    f = design_vertex_fields(np, ds, x[:nv], x[nv:])
    d, a, xt = f["d"], f["a"], f["xt_a"]
    np.testing.assert_allclose(d[U], np.minimum(w[0], ds.d_hi[U]), rtol=0, atol=1e-12)   # d clipped by d^hi
    assert np.all(d[~U] == 0)
    closed = xt >= ds.closure_xi
    assert np.array_equal(closed[U], w[1] >= ds.a_cl[U])               # closes exactly where a_u reaches a_cl
    a_lo = softplus(np, ds.t_min - d, ds.soft_w)[0]
    op = U & ~closed & (w[1] > a_lo)
    np.testing.assert_allclose(a[op], w[1], rtol=0, atol=1e-9)        # a = a_u on every open vertex
    cl = U & ~closed & (w[1] <= a_lo)                                   # D1 clamp: a = a_lo(d), w ≈ max(d + a_u, t_min)
    np.testing.assert_allclose(a[cl], a_lo[cl], rtol=0, atol=1e-12)
    np.testing.assert_allclose(a[closed], ds.a_cl[closed], rtol=0, atol=1e-12)
    assert np.all(closed[~U]) and np.all(J[:nv][~U] == 0) and np.all(J[nv:][~U] == 0)
    print(f"w {w}: open {op.mean():.3f}, clamped {cl.mean():.3f}, closed {(U & closed).mean():.3f}")


def test_uniform_wall_d_clipping():
    ds = _ds(seed=2)
    uw = UniformWall(ds)
    U = ~ds.passive
    nv = len(U)
    x, J = uw.fields((2.0, 3.0), U)
    clip = U & (ds.d_hi <= 2.0)
    assert np.all(x[:nv][clip & (ds.d_hi > 0)] == 1.0) and np.all(J[:nv, 0][clip] == 0)
    lin = U & (ds.d_hi > 2.0)
    np.testing.assert_allclose(J[:nv, 0][lin], 1.0 / ds.d_hi[lin])
    assert np.all(x[:nv][U & (ds.d_hi == 0)] == 0)
    assert uw.d_top == pytest.approx(ds.d_hi[U].max()) and np.allclose(uw.from_s(uw.to_s([1.0, 2.0])), [1.0, 2.0])
    np.testing.assert_allclose(uw.from_s([2.0, -1.0]), [uw.d_top, 0.0])   # bounds


def test_uniform_wall_jacobian_fd():
    ds = _ds(seed=1)
    uw = UniformWall(ds)
    U = ~ds.passive
    nv = len(U)
    w0 = np.array([1.3, 3.3])
    x0, J = uw.fields(w0, U)
    h = 1e-6
    for k in range(2):
        e = np.zeros(2); e[k] = h
        fd = (uw.fields(w0 + e, U)[0] - uw.fields(w0 - e, U)[0]) / (2 * h)
        ok = (np.abs(ds.a_cl - w0[1]) > 1e-3) & (np.abs(ds.d_hi - w0[0]) > 1e-3) & (np.abs(J[:, k].reshape(2, -1)).sum(0) > 0)
        ok2 = np.concatenate([ok, ok])
        sel = ok2 & (J[:, k] != 0)
        rel = np.abs(fd[sel] - J[sel, k]) / np.abs(J[sel, k])
        print(f"∂ξ/∂w{k} rel err: median {np.median(rel):.2e} 99% {np.quantile(rel, 0.99):.2e}")
        assert np.median(rel) < 1e-6 and np.quantile(rel, 0.99) < 1e-3
        assert np.all(np.abs(fd[ok2 & (J[:, k] == 0)]) < 1e-6)
    # a stays a_u while d_u moves (implicit derivative): physical a unchanged on open vertices
    f0 = design_vertex_fields(np, ds, x0[:nv], x0[nv:])
    x1, _ = uw.fields(w0 + [0.2, 0.0], U)
    f1 = design_vertex_fields(np, ds, x1[:nv], x1[nv:])
    a_lo1 = softplus(np, ds.t_min - f1["d"], ds.soft_w)[0]
    op = U & (f0["xt_a"] < ds.closure_xi) & (w0[1] > a_lo1) & (w0[1] > f0["a_lo"])
    np.testing.assert_allclose(f1["a"][op], f0["a"][op], atol=1e-9)



def test_mma_two_variables():
    from cshell.mma import MMA
    opt = MMA(2, 1, move=0.1, con_scale=1.0)
    x = np.array([0.9, 0.9])
    for _ in range(80):                                                 # min x0 + x1 s.t. 0.8 − x0 − 2 x1 ≤ 0
        x = opt.step(x, float(x.sum()), np.ones(2), np.array([0.8 - x[0] - 2 * x[1]]), np.array([[-1.0, -2.0]]))
    assert x.shape == (2,) and abs(x[0]) < 1e-3 and abs(x[1] - 0.4) < 1e-3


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
        assert np.array_equal(u.d_hi, ref.d_hi) and isinstance(u.filt, IdentityFilter)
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


W0 = np.array([1.0, 3.0])                                              # d_u, a_u (mm): open voids, d unclipped mostly


def _xi(uw, U, w):
    return uw.fields(w, U)[0]


def _red(uw, U, w, g_full):
    return np.asarray(g_full, float) @ uw.fields(w, U)[1]              # ∂/∂(d_u, a_u) (mm⁻¹)


@pytest.mark.gpu
@pytest.mark.parametrize("k", [0, 1], ids=["d_u", "a_u"])
def test_uniform_volume_gradient_fd(uw_model, k):
    ctx, m, uw, U = uw_model
    nv = ctx.surf.n_vertices
    e = np.eye(2)[k]

    def f(w):
        x = _xi(uw, U, w)
        return m.dm.volume(m.dm.forward(x[:nv], x[nv:], as_built=False)) / m.V0
    x = _xi(uw, U, W0)
    gd, ga = m.dm.volume_grad(m.dm.forward(x[:nv], x[nv:], as_built=False))
    an = _red(uw, U, W0, np.concatenate([_np(gd), _np(ga)]))[k] / m.V0
    errs = []
    for h in (3e-2, 1e-2, 3e-3, 1e-3):
        fd = (f(W0 + h * e) - f(W0 - h * e)) / (2 * h)
        errs.append(abs(fd - an) / abs(an))
    print(f"V/V0 wrt {'da'[k]}_u: w {W0}, V/V0 {f(W0):.4f}, analytic {an:.6e}, rel errors {errs}")
    assert abs(an) > 0 and min(errs) < 1e-3


@pytest.mark.gpu
@pytest.mark.parametrize("k", [0, 1], ids=["d_u", "a_u"])
@pytest.mark.parametrize("name", ["floor_K", "floor_L"])
def test_uniform_constraint_gradient_fd(uw_model, name, k):
    ctx, m, uw, U = uw_model
    nv = ctx.surf.n_vertices
    e = np.eye(2)[k]
    st = m.settings(1.0)
    base = dict(m.baseline(st), lam_gamma=0.93)

    def ev(w):
        x = _xi(uw, U, w)
        s = m.dm.forward(x[:nv], x[nv:], as_built=True)
        return m.fe_eval(_np(m.dm.rho(s)), st, base, base["c"]), s
    out, s = ev(W0)
    cx = m.dm.cxp
    g_rho = cx.zeros(m.disc.n_elem)
    g_rho[cx.asarray(m.grid_fe.elem_dense)] = cx.asarray(out["dg"][name])
    gd, ga = m.dm.pull_rho_hat(s, g_rho)
    an = _red(uw, U, W0, np.concatenate([_np(gd), _np(ga)]))[k]
    errs = []
    for h in (1e-2, 3e-3, 1e-3, 3e-4):
        fd = (ev(W0 + h * e)[0]["g"][name] - ev(W0 - h * e)[0]["g"][name]) / (2 * h)
        errs.append(abs(fd - an) / abs(an))
    print(f"{name} wrt {'da'[k]}_u: w {W0}, g {out['g'][name]:+.5f}, analytic {an:.6e}, rel errors {errs}")
    assert abs(an) > 0 and min(errs) < 1e-3


@pytest.fixture(scope="module")
def uw_run(tmp_path_factory):
    from cshell.optimise import Context, Run
    # absolute requirements below the solid (C0 1.80 N·mm, λ1,0 4.39 on this grid), so a few iterations thin the wall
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
    wd = np.array([float(r["wall_d"]) for r in hist])
    wa = np.array([float(r["wall_a"]) for r in hist])
    vv = np.array([float(r["V_V0"]) for r in hist])
    print("d_u", wd.round(4).tolist(), "a_u", wa.round(4).tolist(), "V/V0", vv.round(4).tolist(),
          "g_max", [round(float(r["g_max"]), 4) for r in hist])
    assert np.all(np.isfinite(wd)) and np.all(np.isfinite(wa)) and np.all(np.isfinite(vv)) and vv.min() < 0.99
    D = load_design(str(out))
    d_u, a_u = D["wall"]["d"], D["wall"]["a"]
    assert D["wall"]["w"] == pytest.approx(d_u + a_u)
    f = vertex_fields(ctx, D["xi"], hollow=D["hollow"], D_comp=D["D_comp"])
    U = ~f["passive"] & f["hollow_allowed"]
    full = U & (f["tau_a"] == 1.0) & (f["tau_d"] == 1.0)
    np.testing.assert_allclose(f["d"][full], np.minimum(d_u, f["d_hi"][full]), atol=1e-12)
    void = full & (f["xt_a"] < f["closure_xi"]) & (f["a"] < ctx.r_ma)  # open with a void: the inner offset is a_u
    dev = np.abs(f["a"][void] - a_u)
    print(f"d_u {d_u:.4f} a_u {a_u:.4f}: open-with-void vertices {void.sum()}, |a − a_u| median "
          f"{np.median(dev) if dev.size else np.nan:.2e} (closure skirt / D1 clamp raise a)")
    assert void.sum() > 0 and np.median(dev) < 1e-3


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
