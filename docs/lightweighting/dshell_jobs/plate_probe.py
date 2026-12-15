"""SS plate variants: load path, through-thickness and in-plane resolution, b/t."""
import sys, time, numpy as np
sys.path.insert(0, ".")
from dshell import fe, buckling

def plate(b, t, nt, sym, ninp=None, E=1000., nu=0.3):
    h = t / nt
    n = int(round(b / h)) if ninp is None else ninp
    hx = b / n
    # cubic cells only: require hx == h
    m = fe.VoxelMesh(np.ones((n, n, nt)), (0, 0, 0), h)
    X = m.X
    mid = np.isclose(X[:, 2], t / 2) if nt % 2 == 0 else None
    zc = t / 2
    if mid is None:
        raise SystemExit("need even nt")
    e0, eb = np.isclose(X[:, 0], 0), np.isclose(X[:, 0], b)
    ey = np.isclose(X[:, 1], 0) | np.isclose(X[:, 1], b)
    w_fix = np.where(mid & (e0 | eb | ey))[0]
    yb = np.isclose(X[:, 1], b / 2)
    def cons(face):
        wy = np.where(np.isclose(X[face, 1], 0) | np.isclose(X[face, 1], b), .5, 1.)
        wz = np.where(np.isclose(X[face, 2], 0) | np.isclose(X[face, 2], t), .5, 1.)
        w = wy * wz; return w / w.sum()
    f = np.zeros(3 * m.n_nodes)
    fb = np.where(eb)[0]; f[3 * fb] = -cons(fb)
    if sym:
        f0 = np.where(e0)[0]; f[3 * f0] = cons(f0)
        u_fix = np.where(mid & yb & np.isclose(X[:, 0], b / 2))[0] if (n % 2 == 0) else np.where(mid & e0 & yb)[0]
        v_fix = np.where(mid & yb & (e0 | eb))[0]
    else:
        u_fix = np.where(mid & e0)[0]
        v_fix = np.where(mid & e0 & yb)[0]
    dofs = np.concatenate([3 * w_fix + 2, 3 * u_fix, 3 * v_fix + 1])
    sol = fe.solve(m, E, nu, None, None, None, tol=1e-10, fixed_dofs=dofs, f=f, keep=True)
    out = buckling.analyse(m, sol, E, nu, None, X[w_fix], exclude_bc_mm=0.0, tol=1e-6, maxiter=1500)
    lam_ex = 4 * np.pi ** 2 * E / (12 * (1 - nu ** 2)) * (t / b) ** 2 * b * t
    return out["lam1"] / lam_ex - 1, out["lams"][:3], out["converged"], m.n_cells

for (b, t, nt, sym) in [(20, 1, 4, False), (20, 1, 4, True), (20, 1, 2, True), (20, 1, 6, True), (40, 1, 4, True), (40, 1, 2, True)]:
    t0 = time.time()
    e, l, c, nc = plate(b, t, nt, sym)
    print(f"b/t={b/t:.0f} nt={nt} sym={sym}: err {100*e:+.2f} % lams {np.round(l, 3)} conv {c} cells {nc} ({time.time()-t0:.0f} s)", flush=True)
