"""stress_measure.py -- thesis stress measure sigma* for the Chapter 4 Fusion solids (and any ODB of them).

Usage
  python stress_measure.py <field.npz | job.odb> --part {cantilever,lbracket,mbb}
         [--reg registration.json] [--diam-mult 1 2 3] [--out result.json] [--keep-samples]
  An .odb is first exported with `abaqus python export_field.py` (needs `module load apps/abaqus/2023-1`).
  As a library:  import stress_measure as sm;  res = sm.evaluate(field_npz_or_dict, 'cantilever')

Definitions (units mm, MPa)
  Omega        the meshed solid.
  P            TO preserve regions (bolt bosses/pads, load pads) of the TO problem file mapped into the
               Abaqus frame (registration.json, 'adopted').
  Omega_e      evaluation domain = {x in Omega : dist(x, P) > h_TO}  (exclusion = P plus a band of width h_TO).
  sigma_avg(c) = (1/|B(c) n Omega|) * integral over B(c) n Omega of sigma_vM(x) dV,
               B(c) = ball of diameter D = m*h_TO (m = 1 primary; 2, 3 fallbacks) centred at c.
               Because the band (h_TO) exceeds the ball radius (D/2 for m = 1), the ball never enters P.
  sigma*       = max over c in Omega_e of sigma_avg(c)          ('sphere', the adopted measure)
  Also returned: the same with the von Mises of the ball-averaged tensor ('sphere_tensor');
               the literal element-centroid rule (element-mean vM, EVOL-weighted, centroids inside the
               ball, centres at element centroids in Omega_e) ('sphere_centroid_rule');
               raw peak (max integration-point vM); v1 d = 2 mm corrected peak (post.py, centroid mode).

Discretisation of the integral (why not the literal centroid rule): elements of the requirement meshes
(1.0-1.2 mm) are larger than the h_TO ball, so a centroid-inclusion sum contains 0-2 elements and jumps with
the mesh.  Instead the FE stress field itself is integrated: in every C3D10 the stress is linear in x
(exact for straight-sided tets), so the 6 components are fitted exactly through the 4 integration points
(coordinates from COORD), and the ball integral is evaluated with equal-volume sub-tet midpoints
(Bey subdivision, 8^L points per element, weights = detJ at the point, L chosen so the point spacing is
<= D/5).  The measure is then a property of the FE field, independent of how elements cut the ball.

Search: sigma_vM is convex in the stress and the stress is linear in each element, so the element
maximum is at a vertex (U_e = max vertex vM, an exact upper bound).  A first pass gives a lower bound tau of
sigma*; any centre with sigma_avg >= tau lies within D/2 of an element with U_e >= tau, so only those
neighbourhoods are searched (coarse candidates = level-1 sub-tet midpoints, then all fine sample points
within D/2 of the best 30 coarse candidates).
"""
import os, sys, json, argparse, subprocess
import numpy as np
from scipy.spatial import cKDTree

HERE = os.path.dirname(os.path.abspath(__file__))
REG_DEFAULT = os.path.join(os.path.dirname(HERE), 'registration', 'registration.json')
H_TO = {'cantilever': 0.84, 'lbracket': 0.71, 'mbb': 0.84}
ABQ_MODULE = 'apps/abaqus/2023-1'


# ----------------------------------------------------------------------------- geometry of preserve regions
def _sd_prim(p, x):
    """Signed distance (exact) of points x (n,3) to one primitive (negative inside)."""
    Rm = np.array(p['Rot']); c = np.array(p['centre']); s = np.array(p['scale'])
    q = (x - c) @ Rm  # local coordinates (Rm columns = local axes in Abaqus frame)
    if p['shape'] == 'cuboid':
        d = np.abs(q) - s / 2
        return np.linalg.norm(np.maximum(d, 0), axis=1) + np.minimum(d.max(1), 0)
    if p['shape'] == 'cylinder':
        assert abs(s[0] - s[1]) < 1e-6, 'elliptic cylinders not supported'
        rho = np.hypot(q[:, 0], q[:, 1])
        d = np.stack([rho - s[0] / 2, np.abs(q[:, 2]) - s[2] / 2], 1)
        return np.linalg.norm(np.maximum(d, 0), axis=1) + np.minimum(d.max(1), 0)
    raise ValueError(p['shape'])


def preserve_sd(prims, x):
    """Distance-like function of P (union over regions of (union of adds) minus (union of subtracts)).
    Exact outside simple regions; max(sdA, -sdB) is a lower bound of the true distance to A minus B, so
    points are only ever over-excluded (only in the bolt-hole voids, where there is no material)."""
    regions = {}
    for p in prims:
        regions.setdefault(p['region'], []).append(p)
    out = np.full(len(x), np.inf)
    for ps in regions.values():
        add = np.min([_sd_prim(p, x) for p in ps if p['operation'] == 'add'], axis=0)
        subs = [_sd_prim(p, x) for p in ps if p['operation'] == 'subtract']
        sd = np.maximum(add, -np.min(subs, axis=0)) if subs else add
        out = np.minimum(out, sd)
    return out


def load_registration(part, reg=REG_DEFAULT):
    R = json.load(open(reg))
    return R['parts'][part]['adopted']


# ----------------------------------------------------------------------------- field loading
def export_odb(odb, out_npz, step=None):
    cmd = 'module purge >/dev/null 2>&1; module load %s; abaqus python %s %s %s %s' % (
        ABQ_MODULE, os.path.join(HERE, 'export_field.py'), odb, out_npz, step or '')
    subprocess.check_call(['bash', '-lc', cmd])
    return out_npz


def load_field(src):
    if isinstance(src, dict):
        return src
    if src.endswith('.odb'):
        src = export_odb(src, src[:-4] + '_S.npz')
    z = np.load(src, allow_pickle=True)
    F = {k: z[k] for k in z.files}
    nl = F['node_labels']
    lab2i = np.full(nl.max() + 1, -1, dtype=np.int64); lab2i[nl] = np.arange(len(nl))
    F['ci'] = lab2i[F['conn']]
    if 'C_ip' not in F:  # e.g. ODBs without COORD output: quadratic map at the C3D10 IPs (checked vs COORD: 8e-6 mm)
        F['C_ip'] = ip_coords(F); F['_C_ip_computed'] = True
    return F


def vm(S):
    """von Mises from (...,6) S11 S22 S33 S12 S13 S23."""
    s11, s22, s33, s12, s13, s23 = np.moveaxis(S, -1, 0)
    return np.sqrt(0.5 * ((s11 - s22) ** 2 + (s22 - s33) ** 2 + (s33 - s11) ** 2) + 3 * (s12 ** 2 + s13 ** 2 + s23 ** 2))


# ----------------------------------------------------------------------------- C3D10 reference element
def _N10(L):
    """C3D10 shape functions (Abaqus order) at reference points xi=(xi,eta,zeta) (n,3) -> (n,10)."""
    xi, eta, ze = L[:, 0], L[:, 1], L[:, 2]
    l1 = 1 - xi - eta - ze
    return np.stack([l1 * (2 * l1 - 1), xi * (2 * xi - 1), eta * (2 * eta - 1), ze * (2 * ze - 1),
                     4 * l1 * xi, 4 * xi * eta, 4 * eta * l1, 4 * l1 * ze, 4 * xi * ze, 4 * eta * ze], 1)


def _dN10(L):
    xi, eta, ze = L[:, 0], L[:, 1], L[:, 2]
    l1 = 1 - xi - eta - ze
    n = len(L); d = np.zeros((n, 10, 3))
    d[:, 0] = -(4 * l1 - 1)[:, None]
    d[:, 1, 0] = 4 * xi - 1; d[:, 2, 1] = 4 * eta - 1; d[:, 3, 2] = 4 * ze - 1
    d[:, 4] = np.stack([4 * (l1 - xi), -4 * xi, -4 * xi], 1)
    d[:, 5] = np.stack([4 * eta, 4 * xi, 0 * xi], 1)
    d[:, 6] = np.stack([-4 * eta, 4 * (l1 - eta), -4 * eta], 1)
    d[:, 7] = np.stack([-4 * ze, -4 * ze, 4 * (l1 - ze)], 1)
    d[:, 8] = np.stack([4 * ze, 0 * xi, 4 * xi], 1)
    d[:, 9] = np.stack([0 * xi, 4 * ze, 4 * eta], 1)
    return d


def bey_midpoints(level):
    """Midpoints of the 8^level equal-volume sub-tets of the reference tet (Bey's red refinement)."""
    tets = [np.array([[0, 0, 0], [1, 0, 0], [0, 1, 0], [0, 0, 1.0]])]
    for _ in range(level):
        new = []
        for T in tets:
            x0, x1, x2, x3 = T
            m = lambda a, b: 0.5 * (a + b)
            x01, x02, x03, x12, x13, x23 = m(x0, x1), m(x0, x2), m(x0, x3), m(x1, x2), m(x1, x3), m(x2, x3)
            new += [np.array(t) for t in ([x0, x01, x02, x03], [x01, x1, x12, x13], [x02, x12, x2, x23], [x03, x13, x23, x3],
                                          [x01, x02, x03, x13], [x01, x02, x12, x13], [x02, x03, x13, x23], [x02, x12, x13, x23])]
        tets = new
    return np.array([T.mean(0) for T in tets])


_A_, _B_ = 0.5854101966249685, 0.1381966011250105
IP_REF = np.array([[_B_, _B_, _B_], [_A_, _B_, _B_], [_B_, _A_, _B_], [_B_, _B_, _A_]])  # C3D10 IPs 1..4 (xi, eta, zeta)


def ip_coords(F):
    """Integration-point coordinates of C3D10 elements from the quadratic map (used when COORD is not in the ODB)."""
    return np.einsum('qn,enk->eqk', _N10(IP_REF), F['X'][F['ci']])


# ----------------------------------------------------------------------------- per-element linear stress field
def linear_fit(F):
    """Coefficients c (ne,4,6): S(x) = c0 + c[1:].T @ (x - xc), exact through the 4 IPs."""
    C = F['C_ip']; S = F['S_ip']
    xc = C.mean(1)
    A = np.concatenate([np.ones(C.shape[:2] + (1,)), C - xc[:, None, :]], 2)  # (ne,4,4)
    coef = np.linalg.solve(A, S)
    return coef, xc


def element_upper_bound(F, coef, xc):
    Xv = F['X'][F['ci'][:, :4]]  # (ne,4,3) vertices
    Sv = coef[:, :1, :] + np.einsum('evk,ekc->evc', Xv - xc[:, None, :], coef[:, 1:, :])
    return vm(Sv).max(1)


def samples(F, coef, xc, elems, level, chunk=20000):
    """Sample points, weights (volume), stress tensors for the given elements (chunked over elements).
    level: int (same for all) or array (per element)."""
    lev = np.broadcast_to(np.asarray(level), (len(elems),))
    Ps, ws, Ss, Es = [], [], [], []
    for L in np.unique(lev):
        el_all = elems[lev == L]
        Lr = bey_midpoints(int(L))
        N = _N10(Lr); dN = _dN10(Lr)
        for i0 in range(0, len(el_all), chunk):
            el = el_all[i0:i0 + chunk]
            Xe = F['X'][F['ci'][el]]  # (m,10,3)
            P = np.einsum('sn,mnk->msk', N, Xe)
            J = np.einsum('snj,mnk->mskj', dN, Xe)
            ws.append((np.linalg.det(J) / 6.0 / len(Lr)).reshape(-1))
            del J
            Ss.append((coef[el, None, 0, :] + np.einsum('msk,mkc->msc', P - xc[el, None, :], coef[el, 1:, :])).reshape(-1, 6))
            Ps.append(P.reshape(-1, 3)); Es.append(np.repeat(el, len(Lr)))
    return np.concatenate(Ps), np.concatenate(ws), np.concatenate(Ss), np.concatenate(Es)


def ball_average(centres, tree, w, vals, r, chunk=4000):
    """sum(w*vals)/sum(w) over sample points within r of each centre; vals (n,k). Returns (nc,k), (nc,)."""
    out = np.zeros((len(centres), vals.shape[1])); W = np.zeros(len(centres))
    for i0 in range(0, len(centres), chunk):
        c = centres[i0:i0 + chunk]
        tc = cKDTree(c)
        M = tc.sparse_distance_matrix(tree, r, output_type='coo_matrix')
        rows, cols = M.row, M.col
        # sparse_distance_matrix omits exact-zero distances; add self-coincident points explicitly
        d0, j0 = tree.query(c, k=1)
        z = np.where(d0 == 0)[0]
        rows = np.concatenate([rows, z]); cols = np.concatenate([cols, j0[z]])
        ww = w[cols]
        W[i0:i0 + chunk] = np.bincount(rows, ww, len(c))
        for k in range(vals.shape[1]):
            out[i0:i0 + chunk, k] = np.bincount(rows, ww * vals[cols, k], len(c))
    return out / W[:, None], W


def _level_for(F, elems, D, spacing_frac=0.25):
    """Per-element Bey level so that the sample spacing (edge / 2^L) is <= spacing_frac * D (1 <= L <= 3)."""
    Xv = F['X'][F['ci'][elems, :4]]
    he = np.linalg.norm(Xv[:, 1] - Xv[:, 0], axis=1)
    lev = np.clip(np.ceil(np.log2(he / (spacing_frac * D))), 1, 3).astype(int)
    return lev, float(np.median(he))


def sphere_max(F, coef, xc, cen, Ue, in_dom, D, tau0=None):
    """max over c in Omega_e of the ball average of vM (and of the tensor average) for ball diameter D."""
    r = D / 2
    tree_c = cKDTree(cen)
    rho = np.linalg.norm(F['X'][F['ci'][:, :4]] - cen[:, None, :], axis=2).max(1)  # centroid-to-vertex radius
    F['_rho'] = rho
    hmax = float(rho.max())
    em = vm(coef[:, 0, :])  # vM at element centre (for seeding)
    if tau0 is None:
        seed = np.argsort(-np.where(in_dom, em, -np.inf))[:64]
        res0 = _search(F, coef, xc, cen, tree_c, seed, in_dom, r, hmax, D, coarse_only=True)
        tau0 = res0['value']
    # an element can only matter if part of it lies within r of Omega_e: sd(centroid) > band - r - rho
    reach = F['_sdc'] > F['_h'] - r - rho
    hot = np.where((Ue >= tau0) & reach)[0]
    res = _search(F, coef, xc, cen, tree_c, hot, in_dom, r, hmax, D)
    res['tau'] = float(tau0); res['n_hot'] = int(len(hot))
    return res


class _Inside:
    """Point-in-solid test on a subset of elements (straight corner tets)."""
    def __init__(self, F, elems):
        Xv = F['X'][F['ci'][elems, :4]]
        self.X0 = Xv[:, 0]
        self.T = np.linalg.inv(np.stack([Xv[:, 1] - Xv[:, 0], Xv[:, 2] - Xv[:, 0], Xv[:, 3] - Xv[:, 0]], 2))
        self.tree = cKDTree(Xv.mean(1))

    def __call__(self, p):
        _, nb = self.tree.query(p, k=min(24, len(self.X0)))
        lam = self.T[nb] @ (p - self.X0[nb])[:, :, None]
        lam = lam[:, :, 0]
        return bool(((lam >= -1e-9).all(1) & (lam.sum(1) <= 1 + 1e-9)).any())


def _polish(F, c0, tree, w, v, r, inside, step0, tol=0.004):
    """Pattern search of the ball centre (constraint: inside the solid and dist to P >= band)."""
    band = F['_h']
    sd = lambda c: F['_sdP'](c[None])[0]

    def project(c):
        for _ in range(4):
            g = sd(c)
            if g >= band:
                return c
            grad = np.array([(sd(c + e) - sd(c - e)) / 2e-5 for e in np.eye(3) * 1e-5])
            c = c + (band - g + 1e-6) * grad / max(grad @ grad, 1e-12)
        return c if sd(c) >= band - 1e-6 else None

    def val(c):
        i = tree.query_ball_point(c, r)
        return np.sum(w[i] * v[i]) / np.sum(w[i]) if len(i) else -np.inf
    dirs = np.array([[a, b, c] for a in (-1, 0, 1) for b in (-1, 0, 1) for c in (-1, 0, 1) if (a, b, c) != (0, 0, 0)], float)
    dirs /= np.linalg.norm(dirs, axis=1)[:, None]
    c, best, step, nev = np.array(c0, float), val(c0), step0, 1
    while step > tol:
        moved = False
        for d in dirs:
            q = project(c + step * d)
            if q is None or not inside(q):
                continue
            fq = val(q); nev += 1
            if fq > best + 1e-12:
                c, best, moved = q, fq, True
        if not moved:
            step /= 2
    return c, best, nev


def _search(F, coef, xc, cen, tree_c, hot, in_dom, r, hmax, D, coarse_only=False):
    # elements whose samples may enter a ball centred within r of a hot element
    rho = F['_rho']; rh = float(rho[hot].max())
    # nearest-hot distance for every element (memory O(N), no per-element neighbour lists)
    dall, _ = cKDTree(cen[hot]).query(cen, distance_upper_bound=2 * r + rh + hmax + 1e-9)
    near = np.where(np.isfinite(dall))[0].astype(np.int64)
    dnh = dall[near]
    keep = dnh <= 2 * r + rh + rho[near] + 1e-9
    near, dnh = near[keep], dnh[keep]
    level, hmed = _level_for(F, near, D)
    P, w, S, eid = samples(F, coef, xc, near, level)
    v = vm(S)
    tree = cKDTree(P)
    sd = F['_sdP'](P)
    # candidate centres: level-1 midpoints of elements within r + hmax of hot elements, inside Omega_e
    cand_el = near[dnh <= r + rh + rho[near] + 1e-9]
    Pc, _, _, _ = samples(F, coef, xc, cand_el, 1)
    Pc = Pc[F['_sdP'](Pc) > F['_h']]
    if len(Pc) == 0:
        return dict(value=-np.inf)
    # thin the coarse candidates to one per cube of side r/4 (the fine stage and the polish recover the optimum)
    _, keepc = np.unique(np.floor(Pc / (r / 4)).astype(np.int64), axis=0, return_index=True)
    Pc = Pc[np.sort(keepc)]
    vals = np.concatenate([v[:, None], S], 1)
    A, W = ball_average(Pc, tree, w, vals, r)
    top = np.argsort(-A[:, 0])[:30]
    best_c, best = Pc[top[0]], A[top[0]]
    if not coarse_only:
        # refine: every fine sample point within r of the best coarse centres, inside Omega_e
        idx = np.unique(np.concatenate(tree.query_ball_point(Pc[top], r)))
        idx = idx[sd[idx] > F['_h']]
        if len(idx):
            A2, W2 = ball_average(P[idx], tree, w, vals, r)
            j = int(np.argmax(A2[:, 0]))
            if A2[j, 0] > best[0]:
                best_c, best = P[idx[j]], A2[j]
    # polish the best few distinct starts with a constrained pattern search (the maximum often sits on the
    # band boundary, where a candidate lattice alone under-resolves it)
    n_pol = 0
    if not coarse_only:
        inside = _Inside(F, near)
        starts = [best_c] + [Pc[j] for j in top[:10]]
        seen = []
        for c0 in starts:
            if any(np.linalg.norm(c0 - q) < 1.0 for q in seen):
                continue
            seen.append(c0)
            cp, fp, ne = _polish(F, c0, tree, w, v, r, inside, step0=0.5 * hmed / 2 ** int(np.median(level)) + 0.05)
            n_pol += ne
            if fp > best[0]:
                i = tree.query_ball_point(cp, r)
                best_c = cp; best = np.concatenate([[fp], (w[i, None] * S[i]).sum(0) / w[i].sum()])
            if len(seen) == 4:
                break
    # distinct local regions (greedy, >= 4 mm apart) among the coarse candidates
    regions = []
    for j in np.argsort(-A[:, 0]):
        if all(np.linalg.norm(Pc[j] - np.array(q['centre'])) > 4.0 for q in regions):
            regions.append(dict(value=float(A[j, 0]), centre=Pc[j].tolist(), margin_mm=float(F['_sdP'](Pc[j][None])[0] - F['_h'])))
        if len(regions) == 6:
            break
    # tensor-average variant: maximise separately over the same candidates
    t_all = vm(A[:, 1:])
    jt = int(np.argmax(t_all))
    inball = tree.query_ball_point(best_c, r)
    return dict(value=float(best[0]), centre=best_c.tolist(), vm_of_mean_tensor_at_centre=float(vm(best[1:])),
                tensor_value=float(t_all[jt]), tensor_centre=Pc[jt].tolist(),
                margin_to_exclusion_mm=float(F['_sdP'](best_c[None])[0] - F['_h']),
                ball_volume_in_solid=float(w[inball].sum()), ball_volume_full=float(np.pi * D ** 3 / 6),
                n_samples_in_ball=int(len(inball)), max_point_vm_in_ball=float(v[inball].max()),
                top_regions=regions, n_polish_evals=n_pol, sample_level=int(np.max(level)), h_elem_median=hmed, n_candidates=int(len(Pc)), n_sample_points=int(len(P)))


def centroid_rule(F, cen, in_dom, D):
    """Literal rule: EVOL-weighted mean of element-mean vM over elements whose centroid is within D/2 of a centre,
    centres = element centroids in Omega_e."""
    em = np.nanmean(vm(F['S_ip']), axis=1)
    ev = F['evol']
    tree = cKDTree(cen)
    ids = np.where(in_dom)[0]
    M = cKDTree(cen[ids]).sparse_distance_matrix(tree, D / 2, output_type='coo_matrix')
    rows = np.concatenate([M.row, np.arange(len(ids))]); cols = np.concatenate([M.col, ids])  # self (distance 0)
    num = np.bincount(rows, ev[cols] * em[cols], len(ids)); den = np.bincount(rows, ev[cols], len(ids))
    a = num / den
    j = int(np.argmax(a))
    return dict(value=float(a[j]), centre=cen[ids[j]].tolist(), n_elems_in_ball_at_max=int((rows == j).sum()))


def _concave_edge_points_vec(R, post):
    """Vectorised equivalent of v1 post.concave_edge_points (same sharp-edge test, same output point set)."""
    from thickness import boundary
    X = R['X']
    conn = post._idx(R)[R['conn']]
    Fb, O = boundary(conn[:, :4])
    A, B, C = X[Fb[:, 0]], X[Fb[:, 1]], X[Fb[:, 2]]
    n = np.cross(B - A, C - A)
    n /= np.linalg.norm(n, axis=1, keepdims=True) + 1e-30
    cen = (A + B + C) / 3
    n *= np.where(np.einsum('ij,ij->i', X[O] - cen, n) > 0, -1.0, 1.0)[:, None]
    e = np.concatenate([Fb[:, [0, 1]], Fb[:, [1, 2]], Fb[:, [2, 0]]])
    third = np.concatenate([Fb[:, 2], Fb[:, 0], Fb[:, 1]])
    tri = np.tile(np.arange(len(Fb)), 3)
    key = np.sort(e, 1)
    _, inv, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    inv = inv.ravel()
    order = np.argsort(inv, kind='stable')
    inv_s = inv[order]
    two = cnt[inv_s] == 2
    first = np.r_[True, inv_s[1:] != inv_s[:-1]]
    i1 = order[first & two]
    i2 = order[np.r_[False, (~first[1:]) & two[1:]]]
    # pair (i1, i2) by edge id
    assert np.array_equal(inv[i1], inv[i2])
    t1, t2 = tri[i1], tri[i2]
    sharp = np.einsum('ij,ij->i', n[t1], n[t2]) <= np.cos(np.radians(post.SHARP_DEG))
    a, b = key[i1, 0], key[i1, 1]
    mid = 0.5 * (X[a] + X[b])
    conc = np.einsum('ij,ij->i', X[third[i2]] - mid, n[t1]) > 1e-9
    m = sharp & conc
    nodes = np.unique(np.concatenate([a[m], b[m]]))
    return np.vstack([X[nodes], mid[m]]) if m.any() else np.zeros((0, 3))


def corrected_v1(F, delta=2.0):
    """v1 d-corrected peak (post.py, centroid mode): exclude elements with centroid within delta of the
    coupled hole-wall nodes, the loaded pad nodes and the sharp concave edges."""
    sys.path.insert(0, os.path.join(HERE, 'v1_copy'))
    import post
    R = dict(X=F['X'], node_labels=F['node_labels'], conn=F['conn'], elem_labels=F['elem_labels'],
             st_mises_ip=vm(F['S_ip']), evol=F['evol'])
    for k in F:
        if k.startswith('set_'):
            R[k] = F[k]
    names = [k[4:] for k in R if k.startswith('set_HOLE_')] + ['PAD_N']
    mis = np.nanmax(R['st_mises_ip'], axis=1)
    exc = post.elem_mask_near(R, post.set_nodes(R, names), delta)
    cpts = _concave_edge_points_vec(R, post)
    exe = post.elem_mask_near(R, np.array([], dtype=np.int64), delta, cpts) if len(cpts) else np.zeros_like(exc)
    m2 = np.where(exc | exe, -np.inf, mis)
    e = int(np.argmax(m2))
    cen = F['X'][F['ci'][:, :4]].mean(1)
    return dict(value=float(m2[e]), centre=cen[e].tolist(), excluded_vol_frac=float(F['evol'][exc | exe].sum() / F['evol'].sum()))


def evaluate(src, part, reg=REG_DEFAULT, diam_mult=(1, 2, 3), with_v1=True, with_centroid_rule=True, band_mult=1.0):
    F = load_field(src)
    A = load_registration(part, reg)
    h = H_TO[part]
    F['_h'] = band_mult * h  # exclusion band width
    F['_sdP'] = lambda x: preserve_sd(A['prims'], x)
    if 'C_ip' not in F:
        F['C_ip'] = ip_coords(F); F['_C_ip_computed'] = True  # checked against Abaqus COORD on the v1 fields
    if 'evol' not in F:
        from meshtools import element_volumes  # noqa
    coef, xc = linear_fit(F)
    cen = F['X'][F['ci'][:, :4]].mean(1)
    F['_sdc'] = F['_sdP'](cen)
    in_dom = F['_sdc'] > F['_h']
    Ue = element_upper_bound(F, coef, xc)
    vip = vm(F['S_ip'])
    e_raw = int(np.nanargmax(np.nanmax(vip, 1)))
    out = dict(part=part, h_TO=h, band_mm=band_mult * h, n_elem=int(len(F['elem_labels'])), registration_mode=A['mode'],
               raw=dict(value=float(np.nanmax(vip)), centre=cen[e_raw].tolist(),
                        in_eval_domain=bool(in_dom[e_raw])),
               raw_in_domain=dict(value=float(np.nanmax(np.where(in_dom[:, None], vip, -np.inf)))),
               excluded_vol_frac=float(F['evol'][~in_dom].sum() / F['evol'].sum()),
               volume=float(F['evol'].sum()))
    for m in diam_mult:
        out['sphere_D%gh' % m] = sphere_max(F, coef, xc, cen, Ue, in_dom, m * h)
        if with_centroid_rule:
            out['centroid_rule_D%gh' % m] = centroid_rule(F, cen, in_dom, m * h)
    if with_v1:
        out['corrected_d2'] = corrected_v1(F, 2.0)
    for k in ('ALLWK', 'ALLSE'):
        if k in F:
            out[k] = float(F[k])
    out['adopted'] = dict(name='sphere_D1h', value=out['sphere_D1h']['value'] if 'sphere_D1h' in out else None,
                          centre=out.get('sphere_D1h', {}).get('centre'))
    return out


if __name__ == '__main__':
    ap = argparse.ArgumentParser()
    ap.add_argument('src'); ap.add_argument('--part', required=True)
    ap.add_argument('--reg', default=REG_DEFAULT)
    ap.add_argument('--diam-mult', type=float, nargs='+', default=[1, 2, 3])
    ap.add_argument('--no-v1', action='store_true'); ap.add_argument('--no-centroid-rule', action='store_true')
    ap.add_argument('--band-mult', type=float, default=1.0, help='exclusion band width in units of h_TO (default 1)')
    ap.add_argument('--out')
    a = ap.parse_args()
    res = evaluate(a.src, a.part, a.reg, a.diam_mult, not a.no_v1, not a.no_centroid_rule, a.band_mult)
    s = json.dumps(res, indent=1)
    if a.out:
        open(a.out, 'w').write(s)
    print(s if not a.out else 'wrote ' + a.out)
    print('SIGMA* (sphere D=h_TO) = %.3f MPa at %s' % (res['adopted']['value'], np.round(res['adopted']['centre'], 2).tolist()))
