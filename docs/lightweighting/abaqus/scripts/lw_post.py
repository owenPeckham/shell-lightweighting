"""lw_post.py -- S4 additions to a5_post.py for one run (python only, no licence).

  python lw_post.py <dir> <job> --part P [--nimg 3]

Reads <job>_res.npz (extract_v2), <job>_a5.json (a5_post), <job>_lw.npz (lw_mesh: void-surface faces).
Per buckling mode (lambda = 1 + mu, Buckle after the P0 Static step):
  modal strain energy per C3D10 element, U_e = 1/2 int eps(phi):C:eps(phi) dV (4-point Gauss, E 1760, nu 0.42);
  E_v = share of U within 3 t_min = 3.6 mm of an interior void surface (element centroid), V_v = volume share of the
  same elements; tag local iff E_v > 0.5 and E_v >= 1.5 V_v, else global (lightweighting PLAN §12 B1);
  also BC iff > 50 % of U lies within 2 mm of a coupled (hole-wall) node.  v1 L5 type from a5_post kept beside it.
Mode tag v2 (Owen 2026-12-14, supersedes the energy tag): cross-section distortion D (vendor_lw/modetag.py, rule
  modetag/1, D_crit 0.3), elements mapped onto the dshell segmentation of the part ($LW_SEG/<Part>, default
  $WORK/shell-lightweighting/abaqus/seg), strut sections of the segmentation cell size, called exactly as cshell/modes.py
  (element-mean phi, U_e, element volume); falls back to the energy tag if the median element distance > 2 h_seg.
Writes <job>_lw.json and images/<job>_mode<k>.png (first --nimg modes, deformed boundary coloured by |phi|).
"""
import argparse, json, os
import sys
import numpy as np
from scipy.spatial import cKDTree
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), 'vendor_lw'))
PARTDIR = {'cantilever': 'Cantilever', 'lbracket': 'L-bracket', 'mbb': 'MBB'}

E_MOD, NU = 1760.0, 0.42
T_MIN = 1.2
GA, GB = 0.5854101966249685, 0.1381966011250105
GP = np.array([[GB, GB, GB], [GA, GB, GB], [GB, GA, GB], [GB, GB, GA]])   # (xi, eta, zeta); weights 1/24


def dN(xi, eta, zeta):
    """d N_a / d(xi, eta, zeta) for the Abaqus C3D10 node order (corners 1-4, mid 5:(1,2) 6:(2,3) 7:(3,1) 8:(1,4) 9:(2,4) 10:(3,4))"""
    L = np.array([1 - xi - eta - zeta, xi, eta, zeta])
    dL = np.array([[-1, -1, -1], [1, 0, 0], [0, 1, 0], [0, 0, 1]], float)
    out = np.zeros((10, 3))
    for a in range(4):
        out[a] = (4 * L[a] - 1) * dL[a]
    for k, (i, j) in enumerate(((0, 1), (1, 2), (2, 0), (0, 3), (1, 3), (2, 3))):
        out[4 + k] = 4 * (L[i] * dL[j] + L[j] * dL[i])
    return out


DN = np.array([dN(*g) for g in GP])            # 4 x 10 x 3


def element_energy(Xe, Ue):
    """Xe, Ue: (ne, 10, 3) -> strain energy per element and element volume"""
    lam = E_MOD * NU / ((1 + NU) * (1 - 2 * NU)); mu = E_MOD / (2 * (1 + NU))
    W = np.zeros(len(Xe)); V = np.zeros(len(Xe))
    for g in range(4):
        J = np.einsum('ai,eaj->eij', DN[g], Xe)               # dX_j/dxi_i
        detJ = np.linalg.det(J)
        Jinv = np.linalg.inv(J)
        dNx = np.einsum('eij,aj->eai', Jinv, DN[g])            # dN_a/dx_i
        Gu = np.einsum('eai,eaj->eji', dNx, Ue)                # du_j/dx_i
        eps = 0.5 * (Gu + Gu.transpose(0, 2, 1))
        tr = np.einsum('eii->e', eps)
        w = 0.5 * (lam * tr ** 2 + 2 * mu * np.einsum('eij,eij->e', eps, eps))
        W += w * detJ / 6.0 * 0.25 * 1.0                        # sum of the 4 weights 1/24 = 1/6 of detJ (ref vol 1/6)
        V += detJ / 24.0
    return W, V


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('dir'); ap.add_argument('job'); ap.add_argument('--part', required=True)
    ap.add_argument('--nimg', type=int, default=3)
    a = ap.parse_args()
    J = lambda s: os.path.join(a.dir, a.job + s)
    R = dict(np.load(J('_res.npz'), allow_pickle=True))
    nl = R['node_labels']; lab2i = np.full(nl.max() + 1, -1); lab2i[nl] = np.arange(len(nl))
    conn = lab2i[R['conn']]; X = R['X']
    cen = X[conn[:, :4]].mean(1)
    lw = np.load(J('_lw.npz'))
    vf = lw['void_face_cen']
    near_void = np.isfinite(cKDTree(vf).query(cen, k=1, distance_upper_bound=3 * T_MIN)[0]) if len(vf) else np.zeros(len(cen), bool)
    hole = np.unique(np.concatenate([lab2i[R[k]] for k in R if k.startswith('set_HOLE_')]))
    near_bc = np.isfinite(cKDTree(X[hole]).query(cen, k=1, distance_upper_bound=2.0)[0])
    dset = None
    try:
        import modetag
        seg = modetag.load_segmentation(os.path.join(os.environ.get('LW_SEG', '/user/work/ub19899/shell-lightweighting/abaqus/seg'),
                                                     PARTDIR[a.part]))
        region, dist = modetag.map_cells(seg, cen)
        dmed = float(np.median(dist))
        if dmed <= 2.0 * seg['h']:
            groups = modetag.cell_groups(cen, region, seg['kinds'], seg['skel_pts'], seg['skel_region'], seg['h'])
            dset = dict(region=region, groups=groups, kinds=seg['kinds'], dir=seg['dir'], median_dist_mm=dmed,
                        h_sec=seg['h'], n_groups=int(groups.max()) + 1)
        else:
            print('WARNING: elements %.3g mm (median) from the segmentation: energy tag only' % dmed)
    except Exception as e:                                   # noqa: BLE001
        print('WARNING: distortion tag unavailable (%s): energy tag only' % e)
    mj = J('_mesh.json')
    loff = json.load(open(mj)).get('lambda_offset', 1.0) if os.path.exists(mj) else 1.0
    eig = np.asarray(R['bk_eig'], float) + loff          # 1 + mu (Static then Buckle) or mu (D9 buckle-first)
    order = np.argsort(eig)
    modes = []
    Xe = X[conn]
    for rank, i in enumerate(order):
        phi = R['bk_U'][i]
        W = np.zeros(len(conn)); V = np.zeros(len(conn))
        for s in range(0, len(conn), 200000):
            W[s:s + 200000], V[s:s + 200000] = element_energy(Xe[s:s + 200000], phi[conn[s:s + 200000]])
        Ev = float(W[near_void].sum() / W.sum()); Vv = float(V[near_void].sum() / V.sum())
        Ebc = float(W[near_bc].sum() / W.sum())
        tag_e = 'local' if (Ev > 0.5 and Ev >= 1.5 * Vv) else 'global'
        md = dict(rank=rank + 1, abaqus_mode=int(i + 1), **{'lambda': float(eig[i])}, E_v=Ev, V_v=Vv, E_bc=Ebc,
                  tag_energy=tag_e, bc=Ebc > 0.5, x_max=X[int(np.argmax((phi ** 2).sum(1)))].round(2).tolist())
        if dset is not None:
            d = modetag.distortion(phi[conn].mean(1), W, V, dset['region'], dset['groups'], cen, dset['kinds'])
            md.update(tag=d['tag'], D=d['D'], top_region=d['top_region'], top_kind=d['top_kind'],
                      top_energy_share=d['top_energy_share'], tag_rule='modetag/1')
        else:
            md.update(tag=tag_e, D=None, tag_rule='energy (E_v, V_v)')
        modes.append(md)
        tag = md['tag']
        if rank < a.nimg:
            render(X, conn, phi, J, rank + 1, eig[i], tag, Ebc > 0.5, a.dir, a.job)
    pos = [m for m in modes if m['lambda'] > 0]
    out = dict(segmentation=None if dset is None else {k: dset[k] for k in ('dir', 'median_dist_mm', 'h_sec', 'n_groups')},
               job=a.job, part=a.part, vol_mesh_mm3=float(V.sum()), void_band_vol_frac=float(V[near_void].sum() / V.sum()),
               modes=modes, lambda1=pos[0]['lambda'] if pos else None, mode1_tag=pos[0]['tag'] if pos else None,
               mode1_bc=pos[0]['bc'] if pos else None)
    json.dump(out, open(J('_lw.json'), 'w'), indent=1)
    print('LW_POST', json.dumps({k: out[k] for k in ('lambda1', 'mode1_tag', 'mode1_bc', 'void_band_vol_frac')}),
          [(round(m['lambda'], 3), m['tag'], m['D'] and round(m['D'], 2), m['tag_energy'], round(m['E_v'], 2), round(m['V_v'], 2)) for m in modes[:5]])


def render(X, conn, phi, J, k, lam, tag, bc, d, job):
    import matplotlib
    matplotlib.use('Agg')
    import matplotlib.pyplot as plt
    from mpl_toolkits.mplot3d.art3d import Poly3DCollection
    F = np.array([[0, 1, 2], [0, 3, 1], [1, 3, 2], [2, 3, 0]])
    f = conn[:, F].reshape(-1, 3)
    key = np.sort(f, 1)
    _, inv, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    bf = f[cnt[inv.ravel()] == 1]
    a = np.linalg.norm(phi, axis=1); a /= a.max() + 1e-30
    span = np.ptp(X, 0).max(); s = 0.06 * span / (np.linalg.norm(phi, axis=1).max() + 1e-30)
    Y = X + s * phi
    if len(bf) > 300000:
        bf = bf[np.random.default_rng(0).choice(len(bf), 300000, replace=False)]
    fig = plt.figure(figsize=(7, 5)); axp = fig.add_subplot(111, projection='3d')
    pc = Poly3DCollection(Y[bf], array=a[bf].mean(1), cmap='viridis', edgecolor='none', linewidth=0)
    pc.set_clim(0, 1); axp.add_collection3d(pc)
    lo, hi = Y.min(0), Y.max(0); c = 0.5 * (lo + hi); r = 0.5 * (hi - lo).max()
    axp.set_xlim(c[0] - r, c[0] + r); axp.set_ylim(c[1] - r, c[1] + r); axp.set_zlim(c[2] - r, c[2] + r)
    axp.set_axis_off(); fig.colorbar(pc, shrink=0.6, label='normalised |φ|')
    axp.set_title('%s mode %d: λ = %.3f, %s%s' % (job, k, lam, tag, ', BC' if bc else ''), fontsize=9)
    os.makedirs(os.path.join(d, 'images'), exist_ok=True)
    fig.savefig(os.path.join(d, 'images', '%s_mode%d.png' % (job, k)), dpi=110); plt.close(fig)


if __name__ == '__main__':
    main()
