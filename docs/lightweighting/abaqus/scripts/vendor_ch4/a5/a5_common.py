"""a5_common.py -- shared constants of the A5 Abaqus evaluation pipeline (units mm, N, MPa, tonne).

Requirement condition (decisions D5, D6, A1): kinematic coupling of the bolt-hole walls to fully fixed RPs;
uniform pressure P0 / A_pad on the Abaqus load pads (-z); MBB: frictionless hard contact between the central feet
(z = 0 faces, |x| < 100 mm) and an analytic rigid floor.  Geometry of holes, pads and feet in the Abaqus (STEP)
frame, from models/build.py GEO and the A1 requirement meshes (set_PAD_N, set_HOLE_*, set_FEET_FACES bounds).

thickness(): copy of models/thickness.py (v1 inward ray casting), unchanged except for a vectorised boundary().
"""
import numpy as np
from scipy.spatial import cKDTree

P0 = 200.0          # N, total, -z
RHO = 1.04e-9       # t/mm^3 (PA11)
E_MOD, NU = 1760.0, 0.42

PARTS = {
    'cantilever': dict(h_TO=0.84, hglob=1.2, axis=0, r=5.0, span=(0.0, 5.0),
                       holes=[(60, 60), (-60, 60), (60, -60), (-60, -60)],
                       pads=[(140.0, 160.0, -20.0, 20.0)], zpad=70.0, pad_area=800.0, feet=False,
                       cstar=159.76, lstar=3.1899, reg='cantilever'),
    'lbracket': dict(h_TO=0.71, hglob=1.0, axis=2, r=4.263, span=(190.0, 198.0),
                     holes=[(-64, 80), (-104, 0), (-64, -80)],
                     pads=[(-10.0, 10.0, -20.0, 20.0)], zpad=130.0, pad_area=800.0, feet=False,
                     cstar=844.57, lstar=10.32, reg='lbracket'),
    'mbb': dict(h_TO=0.84, hglob=1.2, axis=2, r=5.0, span=(0.0, 5.0),
                holes=[(140, -45), (140, 45), (-140, -45), (-140, 45)],
                pads=[(-5.0, 5.0, -55.0, -35.0), (-5.0, 5.0, 35.0, 55.0)], zpad=50.0, pad_area=400.0, feet=True,
                feet_z=0.0, feet_xmax=100.0,
                cstar=63.05, lstar=12.63, lstar_inloop=12.12, reg='mbb'),  # D25: Abaqus judgement ref = bilateral 12.63; in-loop targets keep 12.12
}


def pt3(G, c, along):
    ax = G['axis']; o = [i for i in range(3) if i != ax]
    p = [0.0, 0.0, 0.0]; p[ax] = along; p[o[0]] = c[0]; p[o[1]] = c[1]
    return np.array(p)


# ------------------------------------------------------------------ v1 thickness (models/thickness.py) ---
FACES = np.array([[0, 2, 1], [0, 1, 3], [1, 2, 3], [0, 3, 2]])  # outward for C3D4 ordering


def boundary(conn4):
    F = conn4[:, FACES].reshape(-1, 3)
    key = np.sort(F, axis=1)
    _, inv, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    b = cnt[inv.ravel()] == 1
    other = np.array([3, 2, 0, 1])
    o = conn4[:, other].reshape(-1)
    return F[b], o[b]


def ray_tri(o, d, A, B, C):
    e1, e2 = B - A, C - A
    p = np.cross(d, e2)
    det = np.einsum('ij,ij->i', e1, p)
    ok = np.abs(det) > 1e-12
    inv = np.where(ok, 1.0 / np.where(ok, det, 1), 0)
    s = o - A
    u = np.einsum('ij,ij->i', s, p) * inv
    q = np.cross(s, e1)
    v = np.einsum('ij,ij->i', d, q) * inv
    t = np.einsum('ij,ij->i', e2, q) * inv
    hit = ok & (u >= -1e-9) & (v >= -1e-9) & (u + v <= 1 + 1e-9) & (t > 1e-6)
    return np.where(hit, t, np.inf)


def thickness(X, conn_idx):
    """v1 inward ray casting: from each boundary-triangle centroid along the inward normal to the first other
    boundary triangle.  Returns centroids, areas, thickness (inf = no hit)."""
    F, O = boundary(conn_idx[:, :4])
    A, B, C = X[F[:, 0]], X[F[:, 1]], X[F[:, 2]]
    cen = (A + B + C) / 3
    n = np.cross(B - A, C - A)
    area = 0.5 * np.linalg.norm(n, axis=1)
    n /= (2 * area)[:, None] + 1e-30
    inward = np.einsum('ij,ij->i', X[O] - cen, n) > 0
    d = np.where(inward[:, None], n, -n)
    tree = cKDTree(cen)
    t = np.full(len(F), np.inf)
    for i in range(len(F)):
        cand = set()
        for s in (0.5, 1.5, 3, 5, 8, 12, 18, 26, 36):
            cand.update(tree.query_ball_point(cen[i] + s * d[i], r=max(2.0, 0.6 * s)))
        cand.discard(i)
        if not cand:
            continue
        c = np.fromiter(cand, dtype=np.int64)
        tt = ray_tri(np.broadcast_to(cen[i], (len(c), 3)), np.broadcast_to(d[i], (len(c), 3)), A[c], B[c], C[c])
        t[i] = tt.min()
    return cen, area, t, F


def wpct(x, w, q):
    o = np.argsort(x)
    cw = np.cumsum(w[o]) / w.sum()
    return float(np.interp(q / 100.0, cw, x[o]))
