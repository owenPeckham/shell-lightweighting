"""
Global linear buckling of the voxel model (PLAN_lightweighting §3.2).

    (K + lambda K_sigma(u)) phi = 0,   lambda_1 = the lowest positive eigenvalue (buckling load factor)

K is the static stiffness on the free DOFs (fe.solve(..., keep=True)). K_sigma is the geometric (initial-stress)
stiffness of the linear stress state of the same load case:

    phi^T K_sigma phi = sum_cells  int_cell  sigma_kl  d_k phi_i  d_l phi_i  dV

with sigma the cell's homogenised centre stress (material stress * fill fraction, constant per cell), 2x2x2 Gauss on
the compatible trilinear shape functions (the incompatible modes do not enter K_sigma). Because the integrand is
delta_ij in the displacement components, K_sigma = S (x) I_3 with S a scalar node-by-node matrix (8x8 per cell),
assembled once and expanded with a Kronecker product. Cells with fill < `vf_min` (0.1) and cells whose centre lies
within `exclude_bc_mm` (2 mm) of a clamped node carry no K_sigma (cshell's rule; the clamp's stress singularity
would otherwise produce spurious local modes).

Eigenproblem: the largest mu = 1/lambda of (-K_sigma) phi = mu K phi, by LOBPCG (scipy) with B = K (SPD), the
smoothed-aggregation AMG hierarchy of the static solve as preconditioner, a block of `n_modes` vectors and warm
starts. lambda_1 = 1 / max(mu > 0); no positive mu means no compressive instability (lambda_1 = inf). Convergence
is judged by our own scale-free residual  ||A x - mu B x|| / (||A x|| + |mu| ||B x||)  of mode 1; a non-converged
solve is retried once with twice the block and iterations, and is reported (never accepted silently).
`reference_eigsh` (ARPACK with a sparse LU of K) is the reference for small problems.
"""
from __future__ import annotations

import time
import warnings

import numpy as np
import scipy.sparse as sp
from scipy.sparse.linalg import LinearOperator, eigsh, lobpcg, splu
from scipy.spatial import cKDTree

from . import fe

_I8 = np.repeat(np.arange(8), 8)
_J8 = np.tile(np.arange(8), 8)


def unit_geometric_matrices() -> np.ndarray:
    """(6, 8, 8): H_v with  S_e = h * sum_v sigma_v H_v  for a cube of side h, Voigt order xx, yy, zz, xy, yz, zx.

    H_kl[a, b] = int dN_a/dx_k dN_b/dx_l dV on the unit cube (2x2x2 Gauss, exact for trilinear N); shear terms
    carry H_kl + H_lk because sigma is symmetric. On a cube of side h, dN ~ 1/h and dV ~ h^3, so H scales with h."""
    gp = np.array([-1.0, 1.0]) / np.sqrt(3.0)
    H = np.zeros((3, 3, 8, 8))
    for xi in gp:
        for eta in gp:
            for zeta in gp:
                G = fe._grad_N(xi, eta, zeta)                       # (8, 3) on the unit cube
                H += np.einsum("ak,bl->klab", G, G) * 0.125         # detJ = (1/2)^3, weight 1
    return np.stack([H[0, 0], H[1, 1], H[2, 2], H[0, 1] + H[1, 0], H[1, 2] + H[2, 1], H[0, 2] + H[2, 0]])


def stress_mask(mesh, clamped_xyz=None, exclude_mm: float = 2.0, vf_min: float = 0.1) -> np.ndarray:
    """Cells that carry K_sigma: fill >= vf_min and centre farther than exclude_mm from every clamped node."""
    keep = mesh.vf >= vf_min
    if clamped_xyz is not None and len(clamped_xyz) and exclude_mm > 0:
        d, _ = cKDTree(np.asarray(clamped_xyz, float)).query(mesh.cell_centres, distance_upper_bound=exclude_mm + 1e-9)
        keep &= ~np.isfinite(d)
    return keep


def geometric_stiffness(mesh, sig_hom: np.ndarray, mask: np.ndarray | None = None, chunk: int = 200000) -> sp.csr_matrix:
    """Global K_sigma (3 n_nodes square, DOF 3*node + axis) from per-cell homogenised stresses (n_cells, 6)."""
    Hu = unit_geometric_matrices().reshape(6, 64)
    sig = np.asarray(sig_hom, np.float64)
    if mask is not None:
        sig = sig * mask[:, None]
    nn = mesh.n_nodes
    S = sp.csr_matrix((nn, nn))
    conn = mesh.conn.astype(np.int64)
    for s in range(0, mesh.n_cells, chunk):
        c = conn[s:s + chunk]
        vals = (mesh.h * sig[s:s + chunk]) @ Hu
        S = S + sp.csr_matrix((vals.ravel(), (c[:, _I8].ravel(), c[:, _J8].ravel())), shape=(nn, nn))
    S.sum_duplicates()
    return sp.kron(S, sp.identity(3, format="csr"), format="csr")


def relative_residuals(A, B, X, mu) -> np.ndarray:
    AX, BX = A @ X, B @ X
    R = AX - BX * mu[None, :]
    den = np.linalg.norm(AX, axis=0) + np.abs(mu) * np.linalg.norm(BX, axis=0)
    return np.linalg.norm(R, axis=0) / np.maximum(den, 1e-300)


def solve_lobpcg(Kff, Ksff, M=None, n_modes: int = 6, tol: float = 1e-6, maxiter: int = 400, X0=None, seed: int = 0,
                 chunk: int = 50, log=None) -> dict:
    """Largest mu of (-Ks) x = mu K x by LOBPCG in calls of up to `chunk` iterations (warm restarts), until mode 1's
    relative residual <= tol or maxiter. M: preconditioner approximating K^-1 (callable or LinearOperator).

    scipy's tolerance is absolute (B-normalised X), so it is set from the current |mu_1| ||B x_1||: from the warm start's
    Rayleigh quotient when X0 is given (the call can then stop early), else after the first call. A restarted call that
    makes no progress (scipy exits after <= 2 iterations, e.g. on an ill-conditioned Gram matrix) gets its trailing
    block vectors re-randomised; three such stalls end the solve (reported as not converged). LWR P3: restarting a cold
    15-iteration chunk stalled at mu_1 < 0 on the MBB, while one 50-iteration first call converges (to ~1e-9)."""
    n = Kff.shape[0]
    d = float(Kff.diagonal().mean())
    B = (Kff * (1.0 / d)).tocsr()
    A = (Ksff * (-1.0 / d)).tocsr()
    rng = np.random.default_rng(seed)
    X = rng.standard_normal((n, n_modes))
    scale = 1e-30
    if X0 is not None:
        m = min(X0.shape[1], n_modes)
        X[:, :m] = X0[:, :m] + 1e-3 * np.linalg.norm(X0[:, :m], axis=0) / np.sqrt(n) * rng.standard_normal((n, m))
        BX = B @ X[:, :m]
        rq = np.einsum("ij,ij->j", X[:, :m], A @ X[:, :m]) / np.maximum(np.einsum("ij,ij->j", X[:, :m], BX), 1e-300)
        j = int(np.argmax(rq))
        if rq[j] > 0:
            scale = rq[j] * np.linalg.norm(BX[:, j]) / np.sqrt(max(X[:, j] @ BX[:, j], 1e-300))
    Mop = None
    if M is not None:
        Mop = M if isinstance(M, LinearOperator) else LinearOperator((n, n), matvec=M, matmat=lambda R: np.column_stack(
            [M(R[:, j]) for j in range(R.shape[1])]), dtype=float)
    its, mu, res, stalls = 0, None, None, 0
    t0 = time.time()
    while its < maxiter:
        it = min(chunk, maxiter - its)
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            mu_, X, hist = lobpcg(A, X, B=B, M=Mop, tol=tol * scale, maxiter=it, largest=True,
                                  retResidualNormsHistory=True)
        done = max(len(hist) - 1, 1)
        its += done
        o = np.argsort(-mu_)
        mu, X = mu_[o], X[:, o]
        res = relative_residuals(A, B, X, mu)
        if log:
            log(f"      LOBPCG it {its}: mu1 = {mu[0]:.6e}, rel res {res[0]:.1e}")
        if res[0] <= tol:
            break
        scale = max(np.abs(mu[0]) * np.linalg.norm(B @ X[:, :1]), 1e-30)
        if done <= 2:
            stalls += 1
            if stalls >= 3:
                break
            X[:, 1:] = X[:, 1:] + 0.1 * rng.standard_normal((n, n_modes - 1)) * np.linalg.norm(X[:, 1:], axis=0) / np.sqrt(n)
    return dict(mu=mu, X=X, residuals=res, iterations=its, converged=bool(res[0] <= tol), t=time.time() - t0)


def reference_eigsh(Kff, Ksff, n_modes: int = 6) -> dict:
    """ARPACK reference: largest mu of (-Ks) x = mu K x with K^-1 from a sparse LU (small problems only)."""
    t0 = time.time()
    lu = splu(Kff.tocsc())
    n = Kff.shape[0]
    Minv = LinearOperator((n, n), matvec=lu.solve, dtype=float)
    mu, X = eigsh(-Ksff, k=n_modes, M=Kff, Minv=Minv, which="LA")
    o = np.argsort(-mu)
    mu, X = mu[o], X[:, o]
    return dict(mu=mu, X=X, residuals=relative_residuals(-Ksff, Kff, X, mu), converged=True, t=time.time() - t0)


def lambdas(mu: np.ndarray) -> np.ndarray:
    """Positive buckling factors 1/mu (ascending) from the mu block; empty if no mu > 0."""
    pos = mu[mu > 0]
    return np.sort(1.0 / pos)


def mode_energy(mesh, phi: np.ndarray, E: float, nu: float) -> np.ndarray:
    """Per-cell strain energy 1/2 phi_e^T K_e phi_e of a mode given on all nodes (n_nodes, 3)."""
    Ke = fe.unit_element_stiffness(nu)
    ue = phi[mesh.conn].reshape(-1, 24)
    return 0.5 * E * mesh.vf * mesh.h * np.einsum("ci,ij,cj->c", ue, Ke, ue)


class WarmStart:
    """Modes of an earlier mesh on the same grid, mapped to a new mesh by node grid index (missing nodes = 0)."""

    def __init__(self, mesh, free, X):
        nshape = np.array(mesh.grid_shape) + 1
        self.lin = np.ravel_multi_index(mesh.node_ijk.T, nshape)
        self.nshape, self.h = nshape, mesh.h
        full = np.zeros((3 * mesh.n_nodes, X.shape[1]))
        full[free] = X
        self.phi = full.reshape(mesh.n_nodes, 3, -1)

    def map(self, mesh, free):
        if not np.array_equal(np.array(mesh.grid_shape) + 1, self.nshape) or mesh.h != self.h:
            return None
        lin = np.ravel_multi_index(mesh.node_ijk.T, self.nshape)
        pos = np.searchsorted(self.lin, lin)
        pos = np.clip(pos, 0, len(self.lin) - 1)
        hit = self.lin[pos] == lin
        out = np.zeros((mesh.n_nodes, 3, self.phi.shape[2]))
        out[hit] = self.phi[pos[hit]]
        return out.reshape(3 * mesh.n_nodes, -1)[free]


def analyse(mesh, sol: dict, E: float, nu: float, clamped_xyz, bc_xyz, cell_kind=None, n_modes: int = 6,
            tol: float = 1e-6, maxiter: int = 400, exclude_bc_mm: float = 2.0, vf_min: float = 0.1,
            warm: WarmStart | None = None, log=None) -> dict:
    """lambda_1 and diagnostics of one statically solved design. `sol` from fe.solve(..., keep=True).

    bc_xyz: nodes of every BC (clamps and loads) for the mode check (energy share within exclude_bc_mm).
    cell_kind: optional per-cell region kind (strut/joint/mount) for the modal energy shares."""
    t0 = time.time()
    _, _, sig_hom = fe.cell_stresses(mesh, sol["u"], E, nu)
    mask = stress_mask(mesh, clamped_xyz, exclude_bc_mm, vf_min)
    free = sol["free"]
    Ks = geometric_stiffness(mesh, sig_hom, mask)
    Ksff = Ks[free][:, free].tocsr()
    del Ks
    t_build = time.time() - t0
    X0 = warm.map(mesh, free) if warm is not None else None
    M = sol["ml"].aspreconditioner(cycle="V") if sol.get("ml") is not None else None
    attempts = []
    r = solve_lobpcg(sol["Kff"], Ksff, M=M, n_modes=n_modes, tol=tol, maxiter=maxiter, X0=X0, log=log)
    attempts.append(dict(block=n_modes, maxiter=maxiter, iterations=r["iterations"], residual=float(r["residuals"][0]),
                         converged=r["converged"]))
    if not r["converged"]:
        if log:
            log(f"    buckling: LOBPCG not converged (res {r['residuals'][0]:.1e} after {r['iterations']} it); "
                f"retry with block {2 * n_modes}, {2 * maxiter} it")
        r = solve_lobpcg(sol["Kff"], Ksff, M=M, n_modes=2 * n_modes, tol=tol, maxiter=2 * maxiter, X0=r["X"], log=log)
        attempts.append(dict(block=2 * n_modes, maxiter=2 * maxiter, iterations=r["iterations"],
                             residual=float(r["residuals"][0]), converged=r["converged"]))
    mu = r["mu"]
    lams = lambdas(mu)
    lam1 = float(lams[0]) if len(lams) else float("inf")
    # mode check: strain-energy shares of mode 1 (and the near-BC share of every positive mode found)
    near = np.zeros(mesh.n_cells, bool)
    if bc_xyz is not None and len(bc_xyz):
        d, _ = cKDTree(np.asarray(bc_xyz, float)).query(mesh.cell_centres, distance_upper_bound=exclude_bc_mm + 1e-9)
        near = np.isfinite(d)
    shares, near_bc = {}, []
    for j in range(len(mu)):
        if mu[j] <= 0:
            continue
        full = np.zeros(3 * mesh.n_nodes)
        full[free] = r["X"][:, j]
        e = mode_energy(mesh, full.reshape(-1, 3), E, nu)
        tot = max(e.sum(), 1e-300)
        near_bc.append(float(e[near].sum() / tot))
        if j == 0 and cell_kind is not None:
            for kd in ("strut", "joint", "mount"):
                shares[kd] = float(e[cell_kind == kd].sum() / tot)
    out = dict(lam1=lam1, lams=[float(x) for x in lams], mu=[float(x) for x in mu], converged=bool(r["converged"]),
               iterations=int(sum(a["iterations"] for a in attempts)), residual=float(r["residuals"][0]),
               residuals=[float(x) for x in r["residuals"]],
               attempts=attempts, t_build=t_build, t_eig=float(r["t"]) if len(attempts) == 1 else
               float(time.time() - t0 - t_build), n_ksigma_cells=int(mask.sum()), mode1_shares=shares,
               mode_near_bc_share=near_bc, flagged_near_bc=[i for i, s in enumerate(near_bc) if s > 0.5])
    out["warm"] = WarmStart(mesh, free, r["X"])
    if log:
        log(f"    buckling: lambda1 = {lam1:.4g} ({'converged' if out['converged'] else 'NOT CONVERGED'}, "
            f"{out['iterations']} it, res {out['residual']:.1e}, {t_build:.1f}+{out['t_eig']:.1f} s)"
            + (f"; modes {out['flagged_near_bc']} have >50% energy within {exclude_bc_mm} mm of a BC"
               if out["flagged_near_bc"] else ""))
    return out
