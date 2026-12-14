"""SS plate with 'hard' simple supports: tangential displacement of every edge node tied (penalty) to its mid-plane node."""
import sys, time, numpy as np, scipy.sparse as sp, pyamg
sys.path.insert(0, ".")
from dshell import fe, buckling

def plate(b, t, nt, E=1000., nu=0.3, hard=True):
    h = t / nt; n = int(round(b / h))
    m = fe.VoxelMesh(np.ones((n, n, nt)), (0, 0, 0), h); X = m.X
    mid = np.isclose(X[:, 2], t / 2)
    e0, eb = np.isclose(X[:, 0], 0), np.isclose(X[:, 0], b)
    ey = np.isclose(X[:, 1], 0) | np.isclose(X[:, 1], b)
    yb = np.isclose(X[:, 1], b / 2)
    w_fix = np.where(mid & (e0 | eb | ey))[0]
    def cons(face):
        wy = np.where(np.isclose(X[face, 1], 0) | np.isclose(X[face, 1], b), .5, 1.)
        wz = np.where(np.isclose(X[face, 2], 0) | np.isclose(X[face, 2], t), .5, 1.)
        w = wy * wz; return w / w.sum()
    f = np.zeros(3 * m.n_nodes)
    fb = np.where(eb)[0]; f[3 * fb] = -cons(fb); f0 = np.where(e0)[0]; f[3 * f0] = cons(f0)
    u_fix = np.where(mid & yb & np.isclose(X[:, 0], b / 2))[0]
    v_fix = np.where(mid & yb & (e0 | eb))[0]
    dofs = np.concatenate([3 * w_fix + 2, 3 * u_fix, 3 * v_fix + 1])
    K = fe.assemble(m, E, nu)
    if hard:
        kp = 1e4 * K.diagonal().max()
        key = {tuple(np.round(X[i, :2] / h).astype(int)): i for i in np.where(mid)[0]}
        rows, cols, vals = [], [], []
        for sel, ax in ((e0 | eb, 1), (ey, 0)):
            for i in np.where(sel & ~mid)[0]:
                j = key[tuple(np.round(X[i, :2] / h).astype(int))]
                a, c = 3 * i + ax, 3 * j + ax
                rows += [a, c, a, c]; cols += [a, c, c, a]; vals += [kp, kp, -kp, -kp]
        K = (K + sp.csr_matrix((vals, (rows, cols)), shape=K.shape)).tocsr()
    free = fe.free_dofs(K.shape[0], fixed_dofs=dofs); Kff = fe.reduce(K, free)
    ml = pyamg.smoothed_aggregation_solver(Kff, B=fe.rigid_body_modes(X)[free], symmetry='hermitian', max_coarse=1000)
    uf = ml.solve(f[free], tol=1e-11, accel='cg', maxiter=3000); u = np.zeros(K.shape[0]); u[free] = uf
    sol = dict(u=u.reshape(-1, 3), Kff=Kff, free=free, ml=ml)
    out = buckling.analyse(m, sol, E, nu, None, X[w_fix], exclude_bc_mm=0.0, tol=1e-6, maxiter=1500)
    lam_ex = 4 * np.pi ** 2 * E / (12 * (1 - nu ** 2)) * (t / b) ** 2 * b * t
    return out["lam1"] / lam_ex - 1, out["lams"][:3], out["converged"]

for b, nt in [(20, 2), (20, 4), (20, 6), (40, 4)]:
    t0 = time.time(); e, l, c = plate(b, 1.0, nt)
    print(f"hard SS b/t={b} nt={nt}: err {100*e:+.2f} % lams {np.round(l,3)} conv {c} ({time.time()-t0:.0f} s)", flush=True)
