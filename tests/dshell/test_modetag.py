"""
Cross-section distortion tag (dshell/modetag.py) and its calibration:  python -m pytest tests/dshell/test_modetag.py -q
(about a minute on one CPU socket; run via dshell/cluster/cpu_test.sh, not on a login node).

Unit checks of the rigid fit: a rigid field has D = 0 (to round-off), any rigid field added to a distortion leaves the
residual unchanged, a field with no rigid content per section (zero-mean, zero-moment) has D = 1.
Calibration (clamped-free, axial tip load, voxel FE + LOBPCG of dshell/buckling.py), first mode:
  (a) solid square column 2 x 2 x 40 mm: Euler bow                            -> global (D 0.000, modes 1-3)
  (b) short square tube b = 16, t = 1, L = 24 mm (b/t = 16): wall buckling     -> local  (D 1.000, 0.540, 0.540)
  (c) slender square tube b = 8, t = 1, L = 80 mm (thin-walled): Euler bow      -> global (D 0.000, modes 1-3)
D_CRIT = 0.3 lies between (margins 0.3 and 0.24).
The analytic mode type of each case is checked first (classical plate vs Euler load), so the calibration cannot pass on a
mis-identified mode. Set DSHELL_TEST_PRINT=1 to print D of modes 1-3.
"""
import os
import sys

import numpy as np

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", ".."))
from dshell import buckling, fe, modetag  # noqa: E402

PRINT = os.environ.get("DSHELL_TEST_PRINT")
E, NU = 1000.0, 0.3


def _p(*a):
    if PRINT:
        print(*a, flush=True)


# ---------------------------------------------------------------------------------------------------------------------
# rigid fit
# ---------------------------------------------------------------------------------------------------------------------
def _cloud(n=400, seed=0):
    rng = np.random.default_rng(seed)
    x = rng.uniform(-1, 1, (n, 3)) * [10, 2, 2]
    grp = np.floor((x[:, 0] + 10) / 1.0).astype(int)
    return rng, x, grp


def test_rigid_field_has_zero_distortion():
    rng, x, grp = _cloud()
    a, th = rng.standard_normal(3), rng.standard_normal(3)
    u = a + np.cross(th, x)
    w = rng.uniform(0.2, 1.0, len(x))
    r = modetag.rigid_residual(x, u, w, grp)
    assert r.max() <= 1e-20 * np.einsum("nk,nk->n", u, u).max() + 1e-24
    out = modetag.distortion(u, np.ones(len(x)), w, np.ones(len(x), int), grp, x)
    assert out["D"] < 1e-12 and out["tag"] == "global"


def test_residual_invariant_to_added_rigid_motion_per_section():
    rng, x, grp = _cloud(seed=1)
    w = rng.uniform(0.2, 1.0, len(x))
    v = rng.standard_normal(x.shape)
    r0 = modetag.rigid_residual(x, v, w, grp)
    u = v.copy()
    for g in np.unique(grp):                      # a different rigid motion in every section
        s = grp == g
        u[s] += rng.standard_normal(3) + np.cross(rng.standard_normal(3), x[s])
    assert np.allclose(modetag.rigid_residual(x, u, w, grp), r0, rtol=1e-8, atol=1e-10)


def test_pure_distortion_has_unit_share():
    rng, x, grp = _cloud(seed=2)
    w = np.ones(len(x))
    v = rng.standard_normal(x.shape)
    # remove the rigid part section by section: v - u_rigid is orthogonal to every rigid motion of its section
    r_field = np.zeros_like(v)
    for g in np.unique(grp):
        s = np.where(grp == g)[0]
        d = x[s] - x[s].mean(0)
        A = np.zeros((len(s), 3, 6))
        A[:, :, :3] = np.eye(3)
        A[:, 0, 4], A[:, 0, 5], A[:, 1, 3], A[:, 1, 5], A[:, 2, 3], A[:, 2, 4] = d[:, 2], -d[:, 1], -d[:, 2], d[:, 0], d[:, 1], -d[:, 0]
        Am = A.reshape(-1, 6)
        p = np.linalg.lstsq(Am, v[s].ravel(), rcond=None)[0]
        r_field[s] = (v[s].ravel() - Am @ p).reshape(-1, 3)
    out = modetag.distortion(r_field, np.ones(len(x)), w, np.ones(len(x), int), grp, x)
    assert abs(out["D"] - 1.0) < 1e-10 and out["tag"] == "local"


def test_strut_sections_follow_a_curved_skeleton():
    # quarter-circle strut of radius 30, section 2 x 2: sections along the arc, ~ arc length / h_sec of them
    th = np.linspace(0, np.pi / 2, 60)
    sp = np.stack([30 * np.cos(th), 30 * np.sin(th), np.zeros_like(th)], 1)
    rng = np.random.default_rng(3)
    t = rng.uniform(0, np.pi / 2, 4000)
    rr = 30 + rng.uniform(-1, 1, 4000)
    xc = np.stack([rr * np.cos(t), rr * np.sin(t), rng.uniform(-1, 1, 4000)], 1)
    sec = modetag.strut_sections(xc, sp, 1.0)
    L = 30 * np.pi / 2
    assert abs((sec.max() + 1) - L) <= 3
    # the section index is monotone in the polar angle (either direction: the arc starts at an arbitrary end)
    assert abs(np.corrcoef(t, sec)[0, 1]) > 0.999


# ---------------------------------------------------------------------------------------------------------------------
# calibration on voxel FE buckling modes
# ---------------------------------------------------------------------------------------------------------------------
def _tube(L, b, t, h):
    """Square tube along x (outer side b, wall t; t = b/2: solid), clamped at x = 0, axial unit load at x = L."""
    n, nt, nx = int(round(b / h)), int(round(t / h)), int(round(L / h))
    sec = np.ones((n, n))
    if 2 * nt < n:
        sec[nt:n - nt, nt:n - nt] = 0.0
    vf = np.repeat(sec[None], nx, axis=0)
    m = fe.VoxelMesh(vf, (0.0, -b / 2, -b / 2), h)
    fixed = np.where(np.isclose(m.X[:, 0], 0))[0]
    tip = np.where(np.isclose(m.X[:, 0], L))[0]
    sol = fe.solve(m, E, NU, fixed, tip, np.array([-1.0, 0, 0]), tol=1e-10, keep=True)
    out = buckling.analyse(m, sol, E, NU, m.X[fixed], np.vstack([m.X[fixed], m.X[tip]]), exclude_bc_mm=0.0,
                           n_modes=4, tol=1e-6, maxiter=800)
    assert out["converged"]
    mu = np.asarray(out["mu"])
    pos = [j for j in np.argsort(-mu) if mu[j] > 0][:3]
    skel = np.stack([np.arange(0, L + 1e-9, h), np.zeros(nx + 1), np.zeros(nx + 1)], 1)
    region = np.ones(m.n_cells, int)
    grp = modetag.cell_groups(m.cell_centres, region, {1: "strut"}, skel, np.ones(len(skel), int), h)
    res = []
    for j in pos:
        phi = out["warm"].phi[:, :, j]
        e = buckling.mode_energy(m, phi, E, NU)
        d = modetag.distortion(phi[m.conn].mean(1), e, m.vf, region, grp, m.cell_centres, {1: "strut"})
        res.append(dict(lam=1.0 / mu[j], **d))
    return res


def _classical(L, b, t):
    """(Euler clamped-free load, SS-plate local load) of the square tube: local governs iff the second is smaller."""
    bi = b - 2 * t
    I, A = (b ** 4 - bi ** 4) / 12.0, b * b - bi * bi
    euler = np.pi ** 2 * E * I / (4 * L * L)
    plate = 4 * np.pi ** 2 * E / (12 * (1 - NU ** 2)) * (t / (b - t)) ** 2 * A if 2 * t < b else np.inf
    return euler, plate


CASES = dict(a_solid_column=(40.0, 2.0, 1.0, 0.5, "global"), b_short_tube=(24.0, 16.0, 1.0, 0.5, "local"),
             c_slender_tube=(80.0, 8.0, 1.0, 0.5, "global"))


def calibration():
    out = {}
    for k, (L, b, t, h, want) in CASES.items():
        eu, pl = _classical(L, b, t)
        r = _tube(L, b, t, h)
        out[k] = dict(want=want, euler=eu, plate=pl, modes=r)
        _p(f"{k}: Euler {eu:.4g}, plate {pl:.4g} (classical type {'local' if pl < eu else 'global'}); "
           + "; ".join(f"mode {i + 1}: lam {m['lam']:.4g} D {m['D']:.3f}" for i, m in enumerate(r)))
    return out


_CAL = {}


def _cal():
    if not _CAL:
        _CAL.update(calibration())
    return _CAL


def test_calibration_cases_are_the_intended_mode_types():
    for k, c in _cal().items():
        assert (c["plate"] < c["euler"]) == (c["want"] == "local"), k
        assert c["plate"] / c["euler"] < 0.5 or c["euler"] / c["plate"] < 0.5, k     # clear margin
        lam = [m["lam"] for m in c["modes"]]
        if c["want"] == "global":       # FE Euler load within 5 %; modes 1-3 all below the plate load
            assert abs(lam[0] / c["euler"] - 1) < 0.05 and max(lam) < 0.5 * c["plate"], (k, lam)
        else:                           # modes 1-3 far below Euler (free loaded edge: below the SS-plate value too)
            assert max(lam) < 0.2 * c["euler"], (k, lam)


def test_calibration_separates_with_margin():
    """Modes 1-3 of every case (all of one type by the classical loads): max D of the global modes < D_CRIT < min D of
    the local ones, with >= 0.2 margin on both sides. Measured (2026-12-14, h = 0.5): global 0.000 (all six modes),
    local 1.000, 0.540, 0.540 -> D_CRIT = 0.3."""
    c = _cal()
    g = max(m["D"] for k in ("a_solid_column", "c_slender_tube") for m in c[k]["modes"])
    loc = min(m["D"] for m in c["b_short_tube"]["modes"])
    _p(f"max global D {g:.3f}, min local D {loc:.3f}, D_CRIT {modetag.D_CRIT}")
    assert g < modetag.D_CRIT < loc
    assert modetag.D_CRIT - g >= 0.2 and loc - modetag.D_CRIT >= 0.2          # margin both sides
    for k, cc in c.items():
        assert all(m["tag"] == cc["want"] for m in cc["modes"]), k


if __name__ == "__main__":
    PRINT = True
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok ", name, flush=True)
