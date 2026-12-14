"""post.py -- metrics from <job>_res.npz files (written by extract.py).

Definitions (units mm, N, MPa, tonne):
  d      work-conjugate load-point displacement = 2*ALLWK/P0 (= F^T u / P0 for the
         uniform pad pressure; linear static).  Also reported: mean pad U3.
  k      P0/d (reported in kN/mm);  c = P0*d (N mm), check: c = 2*ALLWK
  mass   sum(EVOL)*rho
  s_raw  max integration-point von Mises over the model
  s_cor  same, excluding every element with a node within DELTA of the nodes of
         the coupled faces (hole walls; + washer annuli for 'max'), the loaded pad
         faces and (MBB feet variants) the fixed feet, AND every element with a node
         within DELTA of a sharp concave boundary edge (normal angle > 30 deg; e.g. the
         plate/lug-to-member junctions).  s_cor_coupling = couplings/pads only.
  buckle lambda_i sorted by value; lambda1 = lowest positive.
         Localisation indicator L5 = fraction of sum(V_e*|phi|_e^2) carried by the
         most-deformed 5% of the volume (|phi|_e^2 = mean over element nodes).
         Uniform deformation gives L5 = 0.05; L5 -> 1 for a mode confined to 5%.
"""
import numpy as np
from scipy.spatial import cKDTree
from thickness import boundary

SHARP_DEG = 30.0  # normal-angle threshold for a sharp edge (interior dihedral < 150 deg)


def concave_edge_points(R, sharp_deg=SHARP_DEG):
    """Nodes on sharp concave (re-entrant) boundary edges of the tet mesh, plus edge midpoints."""
    X = R['X']
    conn = _idx(R)[R['conn']]
    F, O = boundary(conn[:, :4])
    A, B, C = X[F[:, 0]], X[F[:, 1]], X[F[:, 2]]
    n = np.cross(B - A, C - A)
    n /= np.linalg.norm(n, axis=1, keepdims=True) + 1e-30
    cen = (A + B + C) / 3
    n *= np.where(np.einsum('ij,ij->i', X[O] - cen, n) > 0, -1.0, 1.0)[:, None]  # outward
    edges = {}
    for t, f in enumerate(F):
        for a, b in ((f[0], f[1]), (f[1], f[2]), (f[2], f[0])):
            edges.setdefault((min(a, b), max(a, b)), []).append(t)
    cos_t = np.cos(np.radians(sharp_deg))
    pts, nodes = [], []
    for (a, b), ts in edges.items():
        if len(ts) != 2:
            continue
        t1, t2 = ts
        if n[t1] @ n[t2] > cos_t:
            continue
        mid = 0.5 * (X[a] + X[b])
        third = [v for v in F[t2] if v != a and v != b][0]
        if (X[third] - mid) @ n[t1] > 1e-9:  # face 2 rises above face 1's plane -> concave
            pts.append(mid); nodes += [a, b]
    nodes = np.unique(nodes) if nodes else np.array([], dtype=np.int64)
    P = np.vstack([X[nodes], np.array(pts)]) if len(pts) else np.zeros((0, 3))
    return P, nodes

P0 = 200.0
RHO = 1.04e-9
DELTA = 2.0
L5_LOCAL = 0.5   # L5 above this -> 'local'
MODE = 'centroid'  # exclusion test: 'centroid' (mesh-independent) or 'anynode'


def load(path):
    z = np.load(path, allow_pickle=True)
    return {k: z[k] for k in z.files}


def _idx(R):
    nl = R['node_labels']
    lab2i = np.full(nl.max() + 1, -1, dtype=np.int64)
    lab2i[nl] = np.arange(len(nl))
    return lab2i


def set_nodes(R, names):
    lab2i = _idx(R)
    out = []
    for n in names:
        key = 'set_' + n
        if key in R:
            out.append(lab2i[R[key]])
    return np.unique(np.concatenate(out)) if out else np.array([], dtype=np.int64)


def excluded_sets(R, bc, feet):
    names = [k[4:] for k in R if k.startswith('set_HOLE_')]
    if bc == 'max':
        names += [k[4:] for k in R if k.startswith('set_WASH_')]
    names += ['PAD_N']
    if feet:
        names += ['FEET', 'FEET_FACES']
    return names


def elem_mask_near(R, node_idx, delta, extra_pts=None):
    """True for elements with any node within delta of the given nodes/points."""
    X = R['X']
    lab2i = _idx(R)
    conn = lab2i[R['conn']]
    pts = X[node_idx] if len(node_idx) else np.zeros((0, 3))
    if extra_pts is not None and len(extra_pts):
        pts = np.vstack([pts, np.asarray(extra_pts)])
    tree = cKDTree(pts)
    if MODE == 'centroid':
        # mesh-independent region: element centroid (mean of corner nodes) within delta
        cen = X[conn[:, :4]].mean(axis=1)
        dc, _ = tree.query(cen, k=1, distance_upper_bound=delta * 1.0001)
        return np.isfinite(dc)
    dn, _ = tree.query(X, k=1, distance_upper_bound=delta * 1.0001)
    near_node = np.isfinite(dn)
    return near_node[conn].any(axis=1)


def static_metrics(R, bc, feet, delta=DELTA, extra_pts=None):
    out = {}
    W = float(R['st_ALLWK'])
    out['ALLWK'] = W
    out['d'] = 2 * W / P0
    pad = set_nodes(R, ['PAD_N'])
    out['d_padmean'] = -float(R['st_U'][pad, 2].mean()) if len(pad) else np.nan
    out['k_kN_mm'] = P0 / out['d'] / 1000.0
    out['c_Nmm'] = P0 * out['d']
    out['c_check_2ALLSE'] = 2 * float(R.get('st_ALLSE', np.nan))
    if 'evol' in R:
        out['volume'] = float(R['evol'].sum())
        out['mass_g'] = out['volume'] * RHO * 1e6
    mis = np.nanmax(R['st_mises_ip'], axis=1)
    e_raw = int(np.nanargmax(mis))
    out['s_raw'] = float(mis[e_raw])
    exc = elem_mask_near(R, set_nodes(R, excluded_sets(R, bc, feet)), delta, extra_pts)
    m1 = np.where(exc, -np.inf, mis)
    e_c = int(np.argmax(m1))
    out['s_cor_coupling'] = float(m1[e_c])
    cpts, cnodes = concave_edge_points(R)
    out['n_concave_edge_nodes'] = int(len(cnodes))
    exe = elem_mask_near(R, np.array([], dtype=np.int64), delta, cpts) if len(cpts) else np.zeros_like(exc)
    ex = exc | exe
    if 'evol' in R:
        out['excluded_vol_frac'] = float(R['evol'][ex].sum() / R['evol'].sum())
    out['_excluded_coupling'] = exc
    out['_excluded_edges'] = exe
    m2 = np.where(ex, -np.inf, mis)
    e_cor = int(np.argmax(m2))
    out['s_cor'] = float(m2[e_cor])
    out['n_excluded'] = int(ex.sum())
    lab2i = _idx(R)
    conn = lab2i[R['conn']]
    cen = R['X'][conn[:, :4]].mean(axis=1)
    out['x_s_raw'] = cen[e_raw].tolist()
    out['x_s_cor'] = cen[e_cor].tolist()
    out['n_elem'] = int(len(R['elem_labels']))
    out['_excluded_mask'] = ex
    return out


def buckle_metrics(R):
    eig = np.asarray(R['bk_eig'], dtype=float)
    U = R['bk_U']
    lab2i = _idx(R)
    conn = lab2i[R['conn']]
    V = R['evol'] if 'evol' in R else np.ones(len(conn))
    order = np.argsort(eig)
    modes = []
    for i in range(len(eig)):
        phi2 = (U[i] ** 2).sum(axis=1)
        pe = phi2[conn].mean(axis=1)
        w = V * pe
        srt = np.argsort(-pe)
        cumV = np.cumsum(V[srt]) / V.sum()
        top = srt[cumV <= 0.05]
        L5 = w[top].sum() / w.sum()
        modes.append({'mode': i + 1, 'lambda': float(eig[i]), 'L5': float(L5),
                      'type': 'local' if L5 > L5_LOCAL else 'global',
                      'x_max': R['X'][int(np.argmax(phi2))].tolist()})
    pos = eig[eig > 0]
    return {'eig': eig.tolist(), 'lambda1': float(pos.min()) if len(pos) else np.nan,
            'negative': eig[eig < 0].tolist(), 'modes': modes}
