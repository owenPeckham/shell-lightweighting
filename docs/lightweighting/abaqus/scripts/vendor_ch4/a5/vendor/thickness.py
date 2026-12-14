"""thickness.py -- local section thickness by inward ray casting on a tet mesh.

For every boundary triangle (corner nodes of C3D10 faces) a ray is cast from its
centroid along the inward normal; the distance to the first other boundary
triangle hit is the local thickness there.  Reports area-weighted percentiles
and the location of thin regions.

Usage: python thickness.py <res.npz> [<res.npz> ...]   -> prints + writes <name>_thk.npz
"""
import sys
import numpy as np
from scipy.spatial import cKDTree

FACES = np.array([[0, 2, 1], [0, 1, 3], [1, 2, 3], [0, 3, 2]])  # outward for C3D4 ordering


def boundary(conn4):
    F = conn4[:, FACES].reshape(-1, 3)
    opp = np.repeat(conn4, 4, axis=0)
    key = np.sort(F, axis=1)
    _, inv, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    b = cnt[inv.ravel()] == 1
    # the node of the tet not on the face (for inward orientation)
    other = np.array([[3], [2], [0], [1]])
    o = conn4[np.repeat(np.arange(len(conn4)), 4), np.tile(other.ravel(), len(conn4))]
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


def thickness(X, conn_idx, rmax=40.0):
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
        # candidates: triangles near the ray segment (sample points along the ray)
        cand = set()
        for s in (0.5, 1.5, 3, 5, 8, 12, 18, 26, 36):
            cand.update(tree.query_ball_point(cen[i] + s * d[i], r=max(2.0, 0.6 * s)))
        cand.discard(i)
        if not cand:
            continue
        c = np.fromiter(cand, dtype=np.int64)
        tt = ray_tri(np.broadcast_to(cen[i], (len(c), 3)), np.broadcast_to(d[i], (len(c), 3)), A[c], B[c], C[c])
        t[i] = tt.min()
    return cen, area, t


def wpct(x, w, q):
    o = np.argsort(x)
    cw = np.cumsum(w[o]) / w.sum()
    return np.interp(q / 100.0, cw, x[o])


if __name__ == '__main__':
    for f in sys.argv[1:]:
        z = np.load(f)
        nl = z['node_labels']
        lab2i = np.full(nl.max() + 1, -1)
        lab2i[nl] = np.arange(len(nl))
        cen, area, t = thickness(z['X'], lab2i[z['conn']])
        ok = np.isfinite(t)
        print(f.split('/')[-1], 'n_tri', len(t), 'no-hit', int((~ok).sum()))
        for q in (0.5, 1, 2, 5, 10, 25, 50):
            print('  p%-4g thickness %.2f mm' % (q, wpct(t[ok], area[ok], q)))
        thin = ok & (t < wpct(t[ok], area[ok], 2))
        print('  thin (<p2) regions, centroid sample:', np.round(cen[thin][::max(1, thin.sum() // 8)], 1).tolist())
        np.savez_compressed(f.replace('_res.npz', '_thk.npz'), cen=cen, area=area, t=t)
