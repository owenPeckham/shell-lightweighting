"""
Buckling verification (PLAN_lightweighting §3.2, §3.5):  python -m pytest tests/dshell/test_buckling.py -q
(a few minutes on one CPU socket; run via dshell/cluster/cpu_test.sh, not on a login node).

- K_sigma: symmetry, zero on rigid translations, and its Hessian identity against central finite differences of the
  frozen-stress Green-Lagrange energy  Phi(v) = sum int sigma : E_GL(v) dV  on 2 cells (independent quadrature code)
- LOBPCG (AMG-preconditioned) against the ARPACK/sparse-LU reference, and the eigen-residual
- clamped-free Euler column P_cr = pi^2 E I / (4 L^2) at 3 resolutions: <= 3 % at the finest and converging
- simply supported ('hard' SS) square plate in uniaxial compression, k = 4, b/t = 20, 4 elements through t: <= 5 %
Set DSHELL_TEST_PRINT=1 to print the numbers.
"""
import os
import sys

import numpy as np

sys.path.insert(0, os.path.join(os.path.dirname(__file__), "..", ".."))
from dshell import buckling, fe  # noqa: E402

PRINT = os.environ.get("DSHELL_TEST_PRINT")


def _p(*a):
    if PRINT:
        print(*a, flush=True)


def _two_cells():
    vf = np.ones((2, 1, 1))
    m = fe.VoxelMesh(vf, (0, 0, 0), 0.7)
    rng = np.random.default_rng(1)
    sig = rng.standard_normal((2, 6)) * 10
    return m, sig


def test_ksigma_symmetry_and_translation():
    m, sig = _two_cells()
    Ks = buckling.geometric_stiffness(m, sig).toarray()
    assert np.allclose(Ks, Ks.T, atol=1e-12 * np.abs(Ks).max())
    for d in range(3):
        t = np.zeros(3 * m.n_nodes)
        t[d::3] = 1.0
        assert np.abs(Ks @ t).max() < 1e-12 * np.abs(Ks).max()


def _phi_green(m, sig, v):
    """Frozen-stress energy sum_cells int sigma : E_GL(v) dV, E_GL = sym(H) + 1/2 H^T H, H_ik = d v_i / d x_k."""
    gp = np.array([-1.0, 1.0]) / np.sqrt(3.0)
    detJ = (m.h / 2) ** 3
    V = v.reshape(-1, 3)
    tot = 0.0
    for c in range(m.n_cells):
        S = fe.tensor(sig[c:c + 1])[0]
        ve = V[m.conn[c]]                                   # (8, 3)
        for xi in gp:
            for eta in gp:
                for zeta in gp:
                    G = fe._grad_N(xi, eta, zeta, m.h)      # (8, 3)
                    H = ve.T @ G                            # (3, 3): H_ik = sum_a v_ai dN_a/dx_k
                    E = 0.5 * (H + H.T) + 0.5 * H.T @ H
                    tot += np.sum(S * E) * detJ
    return tot


def test_ksigma_against_fd_of_green_lagrange_tangent():
    m, sig = _two_cells()
    Ks = buckling.geometric_stiffness(m, sig).toarray()
    rng = np.random.default_rng(2)
    v = rng.standard_normal(3 * m.n_nodes)
    w = rng.standard_normal(3 * m.n_nodes)
    err = []
    for eps in (1e-2, 1e-3, 1e-4):
        # second directional derivative d2 Phi / (d a d b) of Phi(v + a w + b w')  ->  w^T Ks w'
        wp = rng.standard_normal(3 * m.n_nodes)
        d2 = (_phi_green(m, sig, v + eps * w + eps * wp) - _phi_green(m, sig, v + eps * w - eps * wp)
              - _phi_green(m, sig, v - eps * w + eps * wp) + _phi_green(m, sig, v - eps * w - eps * wp)) / (4 * eps * eps)
        ex = w @ Ks @ wp
        err.append(abs(d2 - ex) / abs(ex))
    _p("K_sigma vs FD rel. errors:", err)
    assert min(err) < 1e-6


def _column(h, L=40.0, b=2.0, E=1000.0, nu=0.3, P=1.0):
    vf = np.ones((int(round(L / h)), int(round(b / h)), int(round(b / h))))
    m = fe.VoxelMesh(vf, (0, 0, 0), h)
    fixed = np.where(np.isclose(m.X[:, 0], 0))[0]
    tip = np.where(np.isclose(m.X[:, 0], L))[0]
    sol = fe.solve(m, E, nu, fixed, tip, np.array([-P, 0, 0]), tol=1e-10, keep=True)
    return m, sol, fixed, tip


def test_lobpcg_matches_reference_and_residual():
    m, sol, fixed, tip = _column(0.5)
    _, _, sig = fe.cell_stresses(m, sol["u"], 1000.0, 0.3)
    Ks = buckling.geometric_stiffness(m, sig, buckling.stress_mask(m, None, 0.0, 0.1))
    Ksff = fe.reduce(Ks, sol["free"])
    ref = buckling.reference_eigsh(sol["Kff"], Ksff, 6)
    r = buckling.solve_lobpcg(sol["Kff"], Ksff, M=sol["ml"].aspreconditioner(), n_modes=6, tol=1e-6, maxiter=600)
    _p("lobpcg vs eigsh mu1:", r["mu"][0], ref["mu"][0], "res", r["residuals"][0], ref["residuals"][0], "it", r["iterations"])
    assert r["converged"] and r["residuals"][0] <= 1e-6
    assert abs(r["mu"][0] / ref["mu"][0] - 1) < 1e-6
    assert ref["residuals"][0] < 1e-8


def test_euler_column_clamped_free():
    E, nu, L, b, P = 1000.0, 0.3, 40.0, 2.0, 1.0
    Pcr = np.pi ** 2 * E * b ** 4 / 12 / (4 * L ** 2)
    errs = []
    for h in (1.0, 0.5, 0.25):
        m, sol, fixed, tip = _column(h, L, b, E, nu, P)
        out = buckling.analyse(m, sol, E, nu, m.X[fixed], np.vstack([m.X[fixed], m.X[tip]]), exclude_bc_mm=0.0,
                               tol=1e-6, maxiter=600)
        assert out["converged"]
        errs.append(out["lam1"] * P / Pcr - 1)
        _p(f"Euler h={h}: lambda1 = {out['lam1']:.5f}, Pcr = {Pcr:.5f}, err = {100 * errs[-1]:+.2f} %, it {out['iterations']}")
    assert abs(errs[-1]) <= 0.03
    assert abs(errs[-1]) <= abs(errs[-2]) <= abs(errs[0]) + 1e-12


def test_ss_plate_uniaxial_compression():
    """'Hard' simple supports, as in Kirchhoff theory: w = 0 on the mid-plane edge lines and the tangential displacement
    of every edge node tied (exact constraint by substitution) to its mid-plane node, so the edge sections cannot twist. Supporting only the
    mid-plane line ('soft' SS) gives a boundary layer that lowers lambda1 by ~ t/b (-5.7 % at b/t = 20, -2.5 % at 40;
    LWR P1 probe), which is a property of that support, not an error of K_sigma. Loads: consistent tractions on both
    loaded edges, so the prestress is exactly uniform. Expected: Kirchhoff k = 4 less ~1.4 % transverse shear.
    Solved with sparse LU + ARPACK (the constraint is outside fe.solve; LOBPCG is tested on the column)."""
    E, nu, b, t, nt = 1000.0, 0.3, 20.0, 1.0, 4
    h = t / nt
    n = int(round(b / h))
    m = fe.VoxelMesh(np.ones((n, n, nt)), (0, 0, 0), h)
    X = m.X
    mid = np.isclose(X[:, 2], t / 2)
    e0, eb = np.isclose(X[:, 0], 0), np.isclose(X[:, 0], b)
    ey = np.isclose(X[:, 1], 0) | np.isclose(X[:, 1], b)
    yb = np.isclose(X[:, 1], b / 2)
    w_fix = np.where(mid & (e0 | eb | ey))[0]

    def cons(face):
        wy = np.where(np.isclose(X[face, 1], 0) | np.isclose(X[face, 1], b), 0.5, 1.0)
        wz = np.where(np.isclose(X[face, 2], 0) | np.isclose(X[face, 2], t), 0.5, 1.0)
        return wy * wz / (wy * wz).sum()
    P = 1.0
    f = np.zeros(3 * m.n_nodes)
    fb, f0 = np.where(eb)[0], np.where(e0)[0]
    f[3 * fb] = -P * cons(fb)
    f[3 * f0] = P * cons(f0)
    u_fix = np.where(mid & yb & np.isclose(X[:, 0], b / 2))[0]
    v_fix = np.where(mid & yb & (e0 | eb))[0]
    dofs = np.concatenate([3 * w_fix + 2, 3 * u_fix, 3 * v_fix + 1])
    # exact multi-point constraint by substitution: full DOFs = T @ reduced DOFs (slaves copy their master's column)
    import scipy.sparse as sp
    from scipy.sparse.linalg import splu
    ndof = 3 * m.n_nodes
    master = np.arange(ndof)
    key = {tuple(np.round(X[i, :2] / h).astype(int)): i for i in np.where(mid)[0]}
    for sel, ax in ((e0 | eb, 1), (ey, 0)):
        for i in np.where(sel & ~mid)[0]:
            master[3 * i + ax] = 3 * key[tuple(np.round(X[i, :2] / h).astype(int))] + ax
    fixed = np.zeros(ndof, bool)
    fixed[dofs] = True
    indep = np.where((master == np.arange(ndof)) & ~fixed)[0]
    col = -np.ones(ndof, int)
    col[indep] = np.arange(len(indep))
    rows = np.where(col[master] >= 0)[0]
    T = sp.csr_matrix((np.ones(len(rows)), (rows, col[master[rows]])), shape=(ndof, len(indep)))
    K = fe.assemble(m, E, nu)
    Kr = (T.T @ K @ T).tocsc()
    u = T @ splu(Kr).solve(T.T @ f)
    _, _, sig = fe.cell_stresses(m, u.reshape(-1, 3), E, nu)
    Ks = buckling.geometric_stiffness(m, sig)
    r = buckling.reference_eigsh(Kr.tocsr(), (T.T @ Ks @ T).tocsr(), 3)
    lams = buckling.lambdas(r["mu"])
    out = dict(lam1=lams[0], lams=lams, converged=True, iterations=0)
    lam_ex = 4 * np.pi ** 2 * E / (12 * (1 - nu ** 2)) * (t / b) ** 2 * b * t / P
    err = out["lam1"] / lam_ex - 1
    _p(f"SS plate (hard): lambda1 = {out['lam1']:.5f}, Kirchhoff {lam_ex:.5f}, err = {100 * err:+.2f} %, "
       f"it {out['iterations']}, next/first {out['lams'][1] / out['lams'][0]:.4f} (Kirchhoff 6.25/4 = 1.5625)")
    assert out["converged"] and abs(err) <= 0.05


if __name__ == "__main__":
    PRINT = True
    for name, fn in list(globals().items()):
        if name.startswith("test_"):
            fn()
            print("ok ", name, flush=True)
