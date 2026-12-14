"""
Exact sensitivities of V, c and lambda1 with respect to the per-region walls s_r (PLAN_lightweighting §13 C1).

Design map (dshell/field.py, lightweight mode):
    d(x) = sum_r s_r w_r(x),   psi = max(phi - d, -phi - theta Rin)          (forced cells: min(psi, -h))
    fine fraction  f_i  = clip(1/2 - psi_i / h, 0, 1),   V = h^3 sum_i f_i
    FE cell        vf_e = clip(1/2 - psibar_e / H, 0, 1), psibar_e = mean of psi over the e's k^3 block, H = k h
so with a_i = 1[phi - d > -phi - theta Rin] (and not pinned by a forced fill),
    dpsi_i/ds_r  = -w_r,i a_i
    dV/ds_r      =  h^2 sum_i w_r,i a_i 1[0 < f_i < 1]
    dvf_e/ds_r   =  1/(H k^3) sum_{i in e} w_r,i a_i 1[0 < vf_e < 1].

FE model (dshell/fe.py, buckling.py): K = sum_e vf_e E H K^u_e (Voigt mixture, the condensed incompatible-mode element);
K_sigma = sum_e m_e vf_e H sum_v sigma_v(u_e) H_v (x) I_3 with sigma(u_e) = D B0 u_e the material centre stress and m_e
the constant K_sigma mask (fill >= vf_min, away from clamps). Per unit change of vf_e:

    dc/dvf_e        = -E H u_e^T K^u u_e                                                      (K u = f, c = f^T u)
    dlambda/dvf_e   = lambda [ phi^T K_e' phi + lambda ( phi^T dK_sigma,e/dvf_e phi - a_e^T K_e' u_e ) ]
                      with phi^T K phi = 1, K_e' = E H K^u, and the adjoint K a = g, g = d(phi^T K_sigma(u) phi)/du
                      (the stress-redistribution term: K_sigma depends on u, u on vf).

Close eigenvalues (lambda2/lambda1 < agg_ratio, as in cshell): ln lambda1's gradient is replaced by that of the p-norm
aggregate  -ln(gamma mu~),  mu~ = (sum_j mu_j^p)^(1/p) over the positive modes of the block (mu = 1/lambda), with
gamma = mu_1/mu~ held fixed, so the value stays lambda1 and  d ln lambda = sum_j (w_j / (mu~ lambda_j^2)) dlambda_j,
w_j = (mu_j/mu~)^(p-1). All modes share ONE adjoint solve (the right-hand sides are summed with their weights).
"""
from __future__ import annotations

import time

import numpy as np
import scipy.sparse as sp

from . import buckling, fe


def wall_jacobian(grid, theta_a, rin_a, d_a, forced_a, weights, psi_full, mesh, k):
    """(dV/ds (n_r,), dvf/ds sparse (n_cells, n_r)) of one per-region design on the FE mesh with fe_factor k."""
    h = grid.h
    A = grid.phi_a - d_a
    B = -grid.phi_a - theta_a * rin_a
    act = A > B
    psi_a = np.maximum(A, B)
    if forced_a is not None and forced_a.any():
        act &= ~(forced_a & (psi_a > -h))                # psi pinned at -h: no dependence on the walls
        psi_a = psi_a.copy()
        psi_a[forced_a] = np.minimum(psi_a[forced_a], -h)
    fr = 0.5 - psi_a / h
    ramp_f = (fr > 0) & (fr < 1)
    n_r = len(weights)
    dV = np.zeros(n_r)
    # FE-cell lookup: active fine cell -> mesh cell
    nfe = np.array(mesh.grid_shape)
    mesh_lin = np.ravel_multi_index(mesh.cell_ijk.T, tuple(nfe))
    H = k * h
    ramp_e = (mesh.vf > 0) & (mesh.vf < 1)
    rows, cols, vals = [], [], []
    for r, (pos, w) in enumerate(weights):
        if len(pos) == 0:
            continue
        a = act[pos]
        dV[r] = h * h * float(np.sum(w[a & ramp_f[pos]], dtype=np.float64))
        p_, w_ = pos[a], w[a].astype(np.float64)
        ijk = np.stack(np.unravel_index(grid.active[p_], grid.shape), 1) // k
        ok = np.all(ijk < nfe, axis=1)
        lin = np.ravel_multi_index(ijk[ok].T, tuple(nfe))
        c = np.searchsorted(mesh_lin, lin)
        c = np.clip(c, 0, len(mesh_lin) - 1)
        hit = mesh_lin[c] == lin
        c, wv = c[hit], w_[ok][hit]
        keep = ramp_e[c]
        rows.append(c[keep]); cols.append(np.full(int(keep.sum()), r)); vals.append(wv[keep] / (H * k ** 3))
    if rows:
        J = sp.csr_matrix((np.concatenate(vals), (np.concatenate(rows), np.concatenate(cols))), shape=(mesh.n_cells, n_r))
        J.sum_duplicates()
    else:
        J = sp.csr_matrix((mesh.n_cells, n_r))
    return dV, J


def cell_sensitivities(mesh, sol, E, nu, mu, Phi, mask, agg_ratio=1.01, p=8.0, adjoint_tol=1e-10, adjoint_maxiter=800):
    """Per-cell dc/dvf_e and d ln(lambda1)/dvf_e of one statically solved and buckled design.

    sol: fe.solve(..., keep=True) (u, Kff, free, ml); mu: the LOBPCG block's mu = 1/lambda (any order); Phi: the modes
    on all nodes (n_nodes, 3, n_block) in the same order as mu; mask: buckling.stress_mask of the same analysis.
    Returns (dc, dlnlam, info). dlnlam is zero if no mode is positive (no compressive instability)."""
    t0 = time.time()
    h = mesh.h
    Ku = fe.unit_element_stiffness(nu)
    B0 = fe.centre_b_matrix(h)
    D = fe.elasticity_matrix(E, nu)
    ue = sol["u"][mesh.conn].reshape(-1, 24)
    dc = -E * h * np.einsum("ci,ci->c", ue @ Ku, ue)
    mu = np.asarray(mu, float)
    info = dict(aggregate=False, n_modes=0, adjoint_iterations=0, t=0.0)
    pos = np.flatnonzero(mu > 0)
    if len(pos) == 0:
        info["t"] = time.time() - t0
        return dc, np.zeros(mesh.n_cells), info
    pos = pos[np.argsort(-mu[pos])]                        # largest mu = lowest lambda first
    lam = 1.0 / mu[pos]
    if len(pos) >= 2 and lam[1] / lam[0] < agg_ratio:
        mus = mu[pos]
        mut = float(mus.max() * np.sum((mus / mus.max()) ** p) ** (1.0 / p))
        alpha = (mus / mut) ** (p - 1.0) / (mut * lam ** 2)
        info.update(aggregate=True, mu_tilde=mut, gamma=float(mus[0] / mut), p=p)
    else:
        pos, lam, alpha = pos[:1], lam[:1], np.array([1.0 / lam[0]])
    info["n_modes"] = int(len(pos))
    Hu = buckling.unit_geometric_matrices()                # (6, 8, 8)
    sig = ue @ B0.T @ D.T                                  # material centre stress (n_cells, 6)
    m = mask.astype(float)
    direct = np.zeros(mesh.n_cells)
    G = np.zeros(3 * mesh.n_nodes)
    edof = (3 * mesh.conn[:, :, None] + np.arange(3)[None, None, :]).reshape(-1, 24)
    for j, lj, aj in zip(pos, lam, alpha):
        ph = Phi[:, :, j]
        pe = ph[mesh.conn].reshape(-1, 24)
        tK = E * h * np.einsum("ci,ci->c", pe @ Ku, pe)
        nK = float(np.sum(mesh.vf * tK))                   # phi^T K phi (fixed DOFs carry phi = 0)
        pe = pe / np.sqrt(nK)
        tK = tK / nK
        p8 = pe.reshape(-1, 8, 3)
        q = np.einsum("cai,vab,cbi->cv", p8, Hu, p8, optimize=True)   # sum_i phi_i^T H_v phi_i (unit cube)
        tS = m * h * np.einsum("cv,cv->c", sig, q)         # phi^T dK_sigma/dvf_e phi
        direct += aj * lj * (tK + lj * tS)
        ge = (m * mesh.vf * h)[:, None] * (q @ D @ B0)      # d(phi^T K_sigma phi)/du_e
        np.add.at(G, edof.ravel(), (aj * lj * lj) * ge.ravel())
    free = sol["free"]
    res = []
    af = sol["ml"].solve(G[free], tol=adjoint_tol, accel="cg", maxiter=adjoint_maxiter, residuals=res)
    a = np.zeros(3 * mesh.n_nodes)
    a[free] = af
    ae = a.reshape(-1, 3)[mesh.conn].reshape(-1, 24)
    adj = -E * h * np.einsum("ci,ci->c", ae @ Ku, ue)
    info.update(adjoint_iterations=len(res) - 1, adjoint_rel_residual=float(res[-1] / res[0]) if res and res[0] > 0 else 0.0,
                lams=[float(x) for x in lam], t=time.time() - t0)
    return dc, direct + adj, info
