"""lw_mesh.py -- design surface (STL, or a solid STEP) -> validated, thickness-graded C3D10 Abaqus deck with the thesis
requirement condition (no Abaqus, no licence).

  python lw_mesh.py <design.stl|solid.step> --part {cantilever,lbracket,mbb} --job NAME --outdir DIR
                    [--summary summary.json] [--scale 1] [--hwall 0.6] [--hbulk 2.0] [--frac 2] [--grade 0.25]
                    [--eps-mm 0.01] [--threads N]

S0  validate the surface: watertight, consistent winding, shells (outer + sealed voids, signed volumes), volume against
    the tool's summary.json (export.volume_mm3 / mass.V_final_mm3), tolerance 0.5 %.  A STEP is tessellated with gmsh/OCC
    (max facet 0.4 mm, curvature-resolved) first, so the solid goes through the same tetrahedraliser as the designs.
S1  size field s(x) = min(hbulk, min_b [clip(t_b/frac, hwall, hbulk) + grade |x - c_b|]) from inward ray casting
    (t_b = local wall at surface samples b), times --scale; frac 2 puts >= 2 quadratic elements through the 1.2 mm
    minimum wall at hwall 0.6.  fTetWild (pytetwild) with that field as a background mesh, envelope eps-mm (absolute);
    winding-number filtering keeps sealed voids empty.  Promoted to C3D10 (straight mid-side nodes).
    Checks: mesh volume vs surface volume (0.5 %), dihedral angles, no inverted / near-zero-volume elements.
Deck: node sets, surfaces and condition text COPIED from chapter4 requirements/scripts/a5/a5_mesh.py @ c320ddb (vendored in
    vendor_ch4/a5): kinematic coupling of the bolt-hole wall nodes to encastred RPs; uniform pressure P0/A_pad on the pad
    faces; MBB frictionless hard contact of the z = 0 faces with |x| < 100 mm against the analytic rigid floor; steps
    Static (general, NLGEOM=NO, P0) then Buckle (perturbation P0, Lanczos, 10 modes, mu >= -1, lambda = 1 + mu).
Writes DIR/NAME.inp, NAME_mesh.json, NAME_lw.npz (void-surface points for the E_v/V_v mode tags).
"""
import argparse, hashlib, json, os, sys, time
import numpy as np
from scipy.spatial import cKDTree

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'vendor_ch4', 'a5'))
from a5_common import PARTS, P0, RHO, E_MOD, NU, pt3          # noqa: E402
import a5_mesh as A5                                          # noqa: E402  (text constants and helpers only)
import trimesh                                                # noqa: E402


def sha256(path):
    h = hashlib.sha256()
    with open(path, 'rb') as f:
        for b in iter(lambda: f.read(1 << 20), b''):
            h.update(b)
    return h.hexdigest()


def tessellate_step(path, smax=0.4):
    import gmsh
    gmsh.initialize(); gmsh.option.setNumber('General.Terminal', 0)
    gmsh.option.setString('Geometry.OCCTargetUnit', 'MM')
    gmsh.model.occ.importShapes(path); gmsh.model.occ.synchronize()
    vols = gmsh.model.getEntities(3)
    vgeo = sum(gmsh.model.occ.getMass(3, v[1]) for v in vols)
    for k, v in (('Mesh.MeshSizeMax', smax), ('Mesh.MeshSizeMin', 0.02), ('Mesh.MeshSizeFromCurvature', 48),
                 ('Mesh.Algorithm', 6)):
        gmsh.option.setNumber(k, v)
    gmsh.model.mesh.generate(2)
    tags, xyz, _ = gmsh.model.mesh.getNodes()
    et, _, en = gmsh.model.mesh.getElements(2)
    gmsh.finalize()
    tri = np.asarray(en[list(et).index(2)], np.int64).reshape(-1, 3)
    lut = np.zeros(int(tags.max()) + 1, np.int64); lut[tags.astype(np.int64)] = np.arange(len(tags))
    m = trimesh.Trimesh(xyz.reshape(-1, 3), lut[tri], process=True)
    trimesh.repair.fix_normals(m, multibody=True)
    return m, dict(n_volumes=len(vols), volume_geom_mm3=vgeo)


def pad_area_surface(m, G, band=None):
    """area of the source surface's upward faces inside the pad footprints, within band of the pad plane (as the mesh selection)"""
    band = 0.6 * G['h_TO'] if band is None else band
    c, n, a = m.triangles_center, m.face_normals, m.area_faces
    v = m.vertices[m.faces]
    inf = np.zeros(len(c), bool)
    for (x0, x1, y0, y1) in G['pads']:
        inf |= ((v[:, :, 0] > x0 - 1e-3) & (v[:, :, 0] < x1 + 1e-3) & (v[:, :, 1] > y0 - 1e-3) & (v[:, :, 1] < y1 + 1e-3)).all(1)
    return float(a[inf & (n[:, 2] > 0.9) & (np.abs(c[:, 2] - G['zpad']) < band)].sum())


def validate(m):
    """S0 checks of a closed (multi-shell) surface; orients it so the outer shell has positive volume."""
    shells = m.split(only_watertight=False)
    vols = np.array([s.volume for s in shells])
    bb = np.array([np.prod(s.extents) for s in shells])
    outer = int(np.argmax(bb))
    if vols[outer] < 0:          # inverted globally
        m.invert(); vols = -vols
    out = dict(watertight=bool(m.is_watertight), winding_consistent=bool(m.is_winding_consistent),
               n_faces=int(len(m.faces)), n_vertices=int(len(m.vertices)), n_shells=int(len(shells)),
               shell_volumes_mm3=sorted([float(v) for v in vols], key=lambda v: -v),
               n_void_shells=int((vols < 0).sum()), n_positive_shells=int((vols > 0).sum()),
               volume_mm3=float(m.volume), area_mm2=float(m.area), bbox=m.bounds.tolist(),
               euler=int(m.euler_number))
    out['ok_topology'] = out['watertight'] and out['winding_consistent'] and out['n_positive_shells'] == 1
    return out


def wall_thickness(m, nmax=400000, seed=0):
    """inward ray casting from face centroids (area-weighted subsample of <= nmax faces); inf = no hit"""
    rng = np.random.default_rng(seed)
    nf = len(m.faces)
    idx = np.arange(nf) if nf <= nmax else rng.choice(nf, nmax, replace=False, p=m.area_faces / m.area)
    c = m.triangles_center[idx]; n = m.face_normals[idx]
    o = c - 1e-4 * n
    ray = trimesh.ray.ray_pyembree.RayMeshIntersector(m)
    loc, ir, it = ray.intersects_location(o, -n, multiple_hits=False)
    t = np.full(len(idx), np.inf)
    t[ir] = np.linalg.norm(loc - o[ir], axis=1)
    return c, t, m.area_faces[idx]


def kuhn_grid(lo, hi, g, keep_pt):
    """regular grid (spacing g) split into 6 tets per cube; keeps cubes with any corner flagged in keep_pt(points)"""
    n = np.ceil((hi - lo) / g).astype(int) + 1
    ax = [lo[i] + g * np.arange(n[i]) for i in range(3)]
    P = np.stack(np.meshgrid(*ax, indexing='ij'), -1).reshape(-1, 3)
    flag = keep_pt(P)
    I, J, K = np.meshgrid(np.arange(n[0] - 1), np.arange(n[1] - 1), np.arange(n[2] - 1), indexing='ij')
    base = (I * n[1] + J) * n[2] + K
    base = base.ravel()
    off = np.array([0, n[2], n[1] * n[2], n[1] * n[2] + n[2], 1, n[2] + 1, n[1] * n[2] + 1, n[1] * n[2] + n[2] + 1])
    corners = base[:, None] + off[None, :]                     # 8 corners: (i,j,k) bits (i:4? see off order)
    sel = flag[corners].any(1)
    corners = corners[sel]
    # off order: 0 (0,0,0) 1 (0,1,0) 2 (1,0,0) 3 (1,1,0) 4 (0,0,1) 5 (0,1,1) 6 (1,0,1) 7 (1,1,1); Kuhn split along 0-7
    K6 = np.array([[0, 2, 3, 7], [0, 3, 1, 7], [0, 1, 5, 7], [0, 5, 4, 7], [0, 4, 6, 7], [0, 6, 2, 7]])
    T = corners[:, K6].reshape(-1, 4)
    x = P[T]
    neg = np.einsum('ij,ij->i', np.cross(x[:, 1] - x[:, 0], x[:, 2] - x[:, 0]), x[:, 3] - x[:, 0]) < 0
    T[neg] = T[neg][:, [0, 2, 1, 3]]                           # positive orientation for every tet
    used, inv = np.unique(T, return_inverse=True)
    return P[used], inv.reshape(-1, 4).astype(np.int32)


def tet_quality(X, T):
    x = X[T]
    det = np.einsum('ij,ij->i', np.cross(x[:, 1] - x[:, 0], x[:, 2] - x[:, 0]), x[:, 3] - x[:, 0])
    faces = np.array([[1, 2, 3], [0, 3, 2], [0, 1, 3], [0, 2, 1]])
    nrm = []
    for f in faces:
        a, b, c = x[:, f[0]], x[:, f[1]], x[:, f[2]]
        nn = np.cross(b - a, c - a); nrm.append(nn / (np.linalg.norm(nn, axis=1, keepdims=True) + 1e-30))
    dih = []
    for i in range(4):
        for j in range(i + 1, 4):
            dih.append(np.degrees(np.pi - np.arccos(np.clip(np.einsum('ij,ij->i', nrm[i], nrm[j]), -1, 1))))
    dih = np.stack(dih, 1)
    L = np.stack([np.linalg.norm(x[:, i] - x[:, j], axis=1) for i in range(4) for j in range(i + 1, 4)], 1)
    shape = 6 * np.sqrt(2) * np.abs(det) / 6 / L.max(1) ** 3      # 1 for the regular tet
    return det, dih, L, shape


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('src'); ap.add_argument('--part', required=True, choices=list(PARTS))
    ap.add_argument('--job', required=True); ap.add_argument('--outdir', required=True)
    ap.add_argument('--summary', default=None, help="tool summary.json (volume check)")
    ap.add_argument('--ref', choices=['final', 'solid'], default='final',
                    help="summary volume reference: final design (export.volume_mm3) or the tool's solid (mass.solid_g / rho)")
    ap.add_argument('--scale', type=float, default=1.0)
    ap.add_argument('--hwall', type=float, default=0.6); ap.add_argument('--hbulk', type=float, default=2.0)
    ap.add_argument('--frac', type=float, default=2.0); ap.add_argument('--grade', type=float, default=0.25)
    ap.add_argument('--eps-mm', type=float, default=0.01, help='fTetWild envelope (absolute, mm)')
    ap.add_argument('--bg-spacing', type=float, default=1.0, help='background size-grid spacing (mm, x scale)')
    ap.add_argument('--stop-energy', type=float, default=10.0)
    ap.add_argument('--threads', type=int, default=int(os.environ.get('SLURM_CPUS_PER_TASK', '4')))
    ap.add_argument('--numeigen', type=int, default=10); ap.add_argument('--mineig', default='-1.')
    ap.add_argument('--band', type=float, default=None, help='selection band [mm] (default 0.6 h_TO, as A5)')
    ap.add_argument('--buckle-first', type=int, default=None,
                    help='1: Buckle (unloaded base, min eigenvalue 0) before Static (D9, default for parts without the floor contact)')
    ap.add_argument('--check-only', action='store_true', help='S0 only (validate the surface, no mesh)')
    a = ap.parse_args()
    G = PARTS[a.part]
    os.makedirs(a.outdir, exist_ok=True)
    J = lambda s: os.path.join(a.outdir, a.job + s)
    T0 = time.time()
    info = dict(src=os.path.abspath(a.src), src_sha256=sha256(a.src), src_bytes=os.path.getsize(a.src), part=a.part,
                job=a.job, scale=a.scale, hwall=a.hwall * a.scale, hbulk=a.hbulk * a.scale, frac=a.frac, grade=a.grade,
                eps_mm=a.eps_mm, argv=sys.argv)
    # ------------------------------------------------------------------------------------------------ S0 surface
    if a.src.lower().endswith(('.step', '.stp')):
        m, tinfo = tessellate_step(a.src)
        info['tessellation'] = tinfo
    else:
        m = trimesh.load(a.src, process=True, force='mesh')
    s0 = validate(m)
    if 'tessellation' in info:
        s0['volume_ref_mm3'] = info['tessellation']['volume_geom_mm3']; s0['volume_ref_src'] = 'STEP (OCC)'
    if a.summary:
        S = json.load(open(a.summary))
        if a.ref == 'solid':
            vref = S['mass']['solid_g'] / (RHO * 1e6)
        else:
            vref = S.get('export', {}).get('volume_mm3') or S.get('mass', {}).get('V_final_mm3')
            if vref is None and S.get('mass', {}).get('final_g'):      # dshell: SDF field volume x density
                vref = S['mass']['final_g'] / (RHO * 1e6)
        if vref is None:
            raise SystemExit('S0: no reference volume in %s' % a.summary)
        s0['volume_ref_mm3'] = vref; s0['volume_ref_src'] = os.path.abspath(a.summary)
        s0['summary_mass_g'] = S.get('mass', {}).get('final_g')
        s0['summary_export'] = {k: S.get('export', {}).get(k) for k in ('watertight', 'shells', 'void_shells', 'volume_mm3')}
        if 'final mesh' in S:
            s0['summary_final_mesh'] = {k: S['final mesh'].get(k) for k in ('passed', 'watertight', 'shells', 'voids', 'volume_mm3', 'volume_rel_error')}
    if s0.get('volume_ref_mm3'):
        s0['volume_rel_err'] = s0['volume_mm3'] / s0['volume_ref_mm3'] - 1
    s0['pass'] = bool(s0['ok_topology'] and abs(s0.get('volume_rel_err', 0.0)) <= 0.005)
    s0['pad_area_src_mm2'] = pad_area_surface(m, G)
    info['S0'] = s0
    print('S0', json.dumps({k: v for k, v in s0.items() if k != 'bbox'}, default=float), flush=True)
    if a.check_only or not s0['pass']:
        json.dump(info, open(J('_mesh.json'), 'w'), indent=1, default=float)
        sys.exit(0 if s0['pass'] else 6)
    # ------------------------------------------------------------------------------------------------ S1 size field
    hw, hb = a.hwall * a.scale, a.hbulk * a.scale
    T1 = time.time()
    cb, tb, ab = wall_thickness(m)
    ok = np.isfinite(tb)
    sb = np.where(ok, np.clip(tb / a.frac * a.scale, hw, hb), hb)
    thin = sb < hb - 1e-12
    info['thickness'] = dict(n=int(len(tb)), no_hit=int((~ok).sum()), t_s=time.time() - T1,
                             p01=float(np.percentile(tb[ok], 1)), p05=float(np.percentile(tb[ok], 5)),
                             p50=float(np.percentile(tb[ok], 50)), min=float(tb[ok].min()),
                             thin_area_frac=float(ab[thin].sum() / ab.sum()))
    reach = (hb - hw) / a.grade if a.grade > 0 else 0
    g = a.bg_spacing * a.scale
    if thin.any():
        tr = cKDTree(cb[thin]); k = int(min(16, thin.sum()))

        def size_at(P):
            d, i = tr.query(P, k=k, distance_upper_bound=reach + g)
            d = d.reshape(len(P), -1); i = i.reshape(len(P), -1)
            fin = np.isfinite(d)
            sv = np.where(fin, sb[thin][np.where(fin, i, 0)] + a.grade * np.where(fin, d, 0), hb)
            return np.minimum(hb, sv.min(1))
        lo = m.bounds[0] - 2 * g; hi = m.bounds[1] + 2 * g
        near = cKDTree(cb[thin])
        bgX, bgT = kuhn_grid(lo, hi, g, lambda P: np.isfinite(near.query(P, k=1, distance_upper_bound=reach + 2 * g)[0]))
        bgV = np.concatenate([size_at(bgX[i:i + 500000]) for i in range(0, len(bgX), 500000)])
        info['bg'] = dict(spacing=g, n_pts=int(len(bgX)), n_tets=int(len(bgT)), min=float(bgV.min()), reach_mm=reach)
    else:
        bgX = bgT = bgV = None
        info['bg'] = None
    print('size field', json.dumps(info['thickness']), json.dumps(info['bg']), flush=True)
    # ------------------------------------------------------------------------------------------------ fTetWild
    import pytetwild
    diag = float(np.linalg.norm(m.extents))
    T2 = time.time()
    kw = dict(edge_length_abs=hb, epsilon=a.eps_mm / diag, stop_energy=a.stop_energy, num_threads=a.threads,
              quiet=False, loglevel=4)
    if bgX is not None:
        kw.update(bg_vertices=bgX.astype(np.float64), bg_tets=bgT.astype(np.int32), bg_values=bgV.astype(np.float64))
    Xl, Tl = pytetwild.tetrahedralize(np.asarray(m.vertices, np.float64), np.asarray(m.faces, np.int32), **kw)
    info['t_tetwild_s'] = time.time() - T2
    Xl = np.asarray(Xl, float); Tl = np.asarray(Tl, np.int64)
    used = np.unique(Tl); lab = -np.ones(len(Xl), np.int64); lab[used] = np.arange(len(used)); Xl = Xl[used]; Tl = lab[Tl]
    det, dih, Le, shape = tet_quality(Xl, Tl)
    flip = det < 0
    Tl[flip] = Tl[flip][:, [0, 2, 1, 3]]; det = np.abs(det)
    vol = float(det.sum() / 6)
    info['linear'] = dict(n_nodes=int(len(Xl)), n_tets=int(len(Tl)), n_flipped=int(flip.sum()), volume_mm3=vol,
                          volume_rel_err=vol / s0['volume_mm3'] - 1,
                          volume_rel_err_vs_ref=(vol / s0['volume_ref_mm3'] - 1) if s0.get('volume_ref_mm3') else None,
                          min_dihedral_deg=float(dih.min()), frac_dihedral_lt5=float((dih.min(1) < 5).mean()),
                          max_dihedral_deg=float(dih.max()), min_shape=float(shape.min()),
                          n_shape_lt_1e3=int((shape < 1e-3).sum()), min_vol_mm3=float(det.min() / 6),
                          edge_mm=dict(min=float(Le.min()), p50=float(np.median(Le)), max=float(Le.max())))
    print('tetwild', json.dumps(info['linear'], default=float), flush=True)
    # ------------------------------------------------------------------------------------------------ C3D10
    E = np.array([[0, 1], [1, 2], [0, 2], [0, 3], [1, 3], [2, 3]])        # Abaqus C3D10 mid-side order 5..10
    ed = np.sort(Tl[:, E].reshape(-1, 2), 1)
    uq, inv = np.unique(ed, axis=0, return_inverse=True)
    X = np.vstack([Xl, 0.5 * (Xl[uq[:, 0]] + Xl[uq[:, 1]])])
    conn = np.hstack([Tl, len(Xl) + inv.reshape(-1, 6)])
    dj = A5.c3d10_detj(X, conn)
    info['minJ_ratio'] = float((dj / det[:, None]).min())
    # wall resolution: surface edge length against the local wall
    info['n_nodes'] = int(len(X)); info['n_elem'] = int(len(conn)); info['volume_mesh_mm3'] = vol
    info['mass_mesh_g'] = vol * RHO * 1e6
    gate = dict(volume=abs(info['linear']['volume_rel_err']) <= 0.005,
                volume_vs_ref=(abs(info['linear']['volume_rel_err_vs_ref']) <= 0.005) if s0.get('volume_ref_mm3') else None,
                no_inverted=info['minJ_ratio'] > 0, min_dihedral=info['linear']['min_dihedral_deg'] >= 0.25,
                slivers=info['linear']['frac_dihedral_lt5'] <= 1e-3)
    # mesh-size sanity (dshell MBB s1 had 4 M tets with median edge 0.013 mm, all other gates passing)
    gate['median_edge_ge_half_hwall'] = info['linear']['edge_mm']['p50'] >= 0.5 * a.hwall * a.scale
    info['S1_gate'] = gate
    # ------------------------------------------------------------------------------------------------ sets + deck (A5)
    conn = conn                                                  # 0-based into X, Abaqus C3D10 order
    CFACES, OPP = A5.CFACES, np.array([3, 2, 0, 1])
    allf = np.array([[conn[:, f[0]], conn[:, f[1]], conn[:, f[2]]] for f in CFACES]).transpose(2, 0, 1)
    key = np.sort(allf.reshape(-1, 3), axis=1)
    _, inv2, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    isb = (cnt[inv2.ravel()] == 1).reshape(-1, 4)
    be, bf = np.nonzero(isb)
    fn = np.array([A5.face6(f) for f in CFACES])
    bnodes6 = conn[be[:, None], fn[bf]]
    Xc = X[bnodes6[:, :3]]
    farea = 0.5 * np.linalg.norm(np.cross(Xc[:, 1] - Xc[:, 0], Xc[:, 2] - Xc[:, 0]), axis=1)
    nrm = np.cross(Xc[:, 1] - Xc[:, 0], Xc[:, 2] - Xc[:, 0])
    nrm /= np.linalg.norm(nrm, axis=1, keepdims=True) + 1e-30
    fcen = Xc.mean(1)
    inside = X[conn[be, OPP[bf]]]
    nrm *= np.where(np.einsum('ij,ij->i', inside - fcen, nrm) > 0, -1.0, 1.0)[:, None]
    # boundary shells of the volume mesh: outer (largest bbox) and voids, for the E_v/V_v tags
    import scipy.sparse as sp
    tri = bnodes6[:, :3]
    nb = len(tri)
    ii = np.repeat(np.arange(nb), 3); jj = tri.ravel()
    Mft = sp.csr_matrix((np.ones(len(ii)), (ii, jj)), shape=(nb, len(X)))
    adj = (Mft @ Mft.T)
    ncomp, comp = sp.csgraph.connected_components(adj, directed=False)
    ext = [np.prod(np.ptp(fcen[comp == c], axis=0) + 1e-9) for c in range(ncomp)]
    outer = int(np.argmax(ext))
    void_face = comp != outer
    info['mesh_shells'] = dict(n=int(ncomp), void_area_mm2=float(farea[void_face].sum()),
                               outer_area_mm2=float(farea[~void_face].sum()))
    band = a.band if a.band is not None else 0.6 * G['h_TO']
    info['select_band_mm'] = band
    sets, surfs = {}, {}
    ax = G['axis']; o = [i for i in range(3) if i != ax]; z0, z1 = G['span']
    info['holes'] = []; hact = []
    for hi, cc in enumerate(G['holes']):
        along = fcen[:, ax]
        rho = np.hypot(fcen[:, o[0]] - cc[0], fcen[:, o[1]] - cc[1])
        mm_ = (along > z0 - 1e-3) & (along < z1 + 1e-3) & (rho < G['r'] + 1.5) & (np.abs(nrm[:, ax]) < 0.7) & ~void_face
        if not mm_.any():
            raise RuntimeError('no hole wall faces near %s' % (cc,))
        hact.append(hi)
        rdet = float(rho[mm_].min())
        sel = mm_ & (rho < rdet + band)
        sets['HOLE_%d' % len(hact)] = np.unique(bnodes6[sel])
        rn = np.hypot(X[sets['HOLE_%d' % len(hact)], o[0]] - cc[0], X[sets['HOLE_%d' % len(hact)], o[1]] - cc[1])
        info['holes'].append(dict(centre=cc, r_detected=rdet, r_nodes=[float(rn.min()), float(rn.max())],
                                  n_nodes=int(len(rn)), wall_area=float(farea[sel].sum()),
                                  area_nominal=float(2 * np.pi * rdet * (z1 - z0))))
    infoot = np.zeros(len(be), bool)
    for (x0, x1, y0, y1) in G['pads']:
        xc, yc = X[bnodes6[:, :3], 0], X[bnodes6[:, :3], 1]
        infoot |= ((xc > x0 - 1e-3) & (xc < x1 + 1e-3) & (yc > y0 - 1e-3) & (yc < y1 + 1e-3)).all(1)
    pf = infoot & (nrm[:, 2] > 0.9) & (np.abs(fcen[:, 2] - G['zpad']) < band) & ~void_face
    surfs['PAD'] = pf
    sets['PAD_N'] = np.unique(bnodes6[pf])
    pad_area = float(farea[pf].sum())
    info['pad_area'] = pad_area; info['pad_area_nominal'] = G['pad_area']
    info['pad_area_projected'] = float((farea[pf] * nrm[pf, 2]).sum())
    info['pad_z_range'] = [float(fcen[pf, 2].min()), float(fcen[pf, 2].max())] if pf.any() else None
    info['pad_pressure'] = P0 / pad_area
    if G['feet']:
        ff = (nrm[:, 2] < -0.9) & (np.abs(fcen[:, 2] - G['feet_z']) < band) & (np.abs(X[bnodes6[:, :3], 0]) < G['feet_xmax']).all(1) & ~void_face
        surfs['FEET_SURF'] = ff
        sets['FEET_FACES'] = np.unique(bnodes6[ff])
        info['feet_area'] = float(farea[ff].sum())
        info['feet_bbox'] = [X[sets['FEET_FACES']].min(0).tolist(), X[sets['FEET_FACES']].max(0).tolist()]
        info['zmin_all'] = float(X[:, 2].min())
    info['S1_gate']['sets_nonempty'] = all(len(v) for v in sets.values())
    # pad: the mesh must reproduce the source surface's pad (+-1 %); the deviation from the nominal footprint (exported
    # surfaces round the pad edges by ~0.1-0.2 mm) is reported only: the load is exactly P0 (p = P0 / A_selected)
    info['pad_area_rel_nominal'] = pad_area / G['pad_area'] - 1
    info['pad_area_rel_src'] = pad_area / s0['pad_area_src_mm2'] - 1
    info['S1_gate']['pad_area_vs_src_1pct'] = abs(info['pad_area_rel_src']) <= 0.01
    info['S1_pass'] = bool(all(v for v in info['S1_gate'].values() if v is not None))
    # ---- deck text: A5 a5_mesh.py (coupling support, floor = contact, no probe), copied
    L = []
    L.append('*Heading\n** lw_mesh (A5 condition): %s  part %s  scale %g  src %s\n*Preprint, echo=NO, model=NO, history=NO, contact=NO\n'
             % (a.job, a.part, a.scale, os.path.basename(a.src)))
    L.append('**\n** PARTS\n**\n')
    contact_floor = bool(G['feet'])
    info['floor'] = 'contact' if contact_floor else None
    if contact_floor:
        L.append(A5.FLOOR_PART)
    INST = A5.INST
    L.append('*Part, name=PART-1\n*End Part\n**\n** ASSEMBLY\n**\n*Assembly, name=Assembly\n**\n')
    L.append('*Instance, name=%s, part=PART-1\n*Node\n' % INST)
    L.append(''.join('%d, %.9g, %.9g, %.9g\n' % (i + 1, *X[i]) for i in range(len(X))))
    L.append('*Element, type=C3D10\n')
    L.append(''.join('%d, %s\n' % (e + 1, ', '.join(str(n + 1) for n in conn[e])) for e in range(len(conn))))
    L.append('*Nset, nset=ALLN, generate\n1, %d, 1\n*Elset, elset=ALLE, generate\n1, %d, 1\n' % (len(X), len(conn)))
    L.append('*Solid Section, elset=ALLE, material=PA11_MJF_XY\n,\n*End Instance\n**\n')
    if contact_floor:
        L.append(A5.FLOOR_INST)
    nh = len(hact)
    L.append('*Node\n' + ''.join('%d, %.9g, %.9g, %.9g\n' % (k + 1, *pt3(G, G['holes'][hact[k]], 0.5 * (z0 + z1))) for k in range(nh)))
    for k in range(nh):
        L.append('*Nset, nset=RP_HOLE%d\n%d,\n' % (k + 1, k + 1))
    L.append('*Nset, nset=RP_ALL\n' + ', '.join(str(k + 1) for k in range(nh)) + '\n')
    for name, labs in sets.items():
        L.append('*Nset, nset=%s, instance=%s\n' % (name, INST) + A5.lines16(labs + 1))
    for name, msk in surfs.items():
        for fi in range(4):
            mm_ = msk & (bf == fi)
            if mm_.any():
                L.append('*Elset, elset=_%s_S%d, internal, instance=%s\n' % (name, fi + 1, INST) + A5.lines16(be[mm_] + 1))
        L.append('*Surface, type=ELEMENT, name=%s\n' % name)
        for fi in range(4):
            if (msk & (bf == fi)).any():
                L.append('_%s_S%d, S%d\n' % (name, fi + 1, fi + 1))
    if contact_floor:
        L.append('*Nset, nset=FLOOR_RP, instance=Floor-1\n 1,\n')
    for k in range(nh):
        L.append('*Surface, type=NODE, name=BOLT_%d_CNS_, internal\nHOLE_%d, 1.\n' % (k + 1, k + 1))
        L.append('** Constraint: Bolt%d\n*Coupling, constraint name=Bolt%d, ref node=RP_HOLE%d, surface=BOLT_%d_CNS_\n*Kinematic\n'
                 % (k + 1, k + 1, k + 1, k + 1))
    L.append('*End Assembly\n**\n** MATERIALS\n**\n*Material, name=PA11_MJF_XY\n*Density\n%g,\n*Elastic\n%g, %g\n' % (RHO, E_MOD, NU))
    bcs = ['RP_ALL, ENCASTRE']
    contact = ''
    if contact_floor:
        bcs.append('FLOOR_RP, ENCASTRE')
        L.append('**\n** INTERACTION PROPERTIES\n**\n*Surface Interaction, name=Floor_Contact\n1.,\n*Friction\n 0.,\n'
                 '*Surface Behavior, pressure-overclosure=HARD\n')
        contact = ('**\n** INTERACTIONS\n**\n*Contact\n*Contact Inclusions\nFEET_SURF, Floor-1.Floor_Surface\n'
                   '*Contact Property Assignment\n ,  , Floor_Contact\n')
    L.append('**\n** BOUNDARY CONDITIONS\n**\n*Boundary\n' + '\n'.join(bcs) + '\n')
    L.append(contact)
    p = info['pad_pressure']
    L.append('** ----------------------------------------------------------------\n'
             '*Step, name=Static, nlgeom=NO, inc=200\n*Static\n1., 1., 1e-05, 1.\n'
             '*Dsload\nPAD, P, %.10g\n' % p
             + '*Restart, write, frequency=0\n*Output, field\n*Node Output\nCF, RF, U\n'
             '*Element Output, directions=YES\nE, EVOL, S, COORD\n'
             + ('*Contact Output\nCDISP, CSTRESS, CFORCE, CSTATUS\n' if contact else '')
             + '*Output, history\n*Energy Output\nALLWK, ALLSE, ALLIE, ALLFD, ALLPD\n*End Step\n')
    lc = ''.join('*Boundary, op=NEW, load case=%d\n' % k + '\n'.join(bcs) + '\n' for k in (1, 2))
    L.append('** ----------------------------------------------------------------\n'
             '*Step, name=Buckle, nlgeom=NO, perturbation\n*Buckle, eigensolver=lanczos\n%d, %s, , , \n' % (a.numeigen, a.mineig)
             + lc + '*Dsload, op=NEW\nPAD, P, %.10g\n' % p
             + '*Restart, write, frequency=0\n*Output, field\n*Node Output\nU\n*NODE FILE\nU\n*End Step\n')
    bfirst = (not G['feet']) if a.buckle_first is None else bool(a.buckle_first)
    if bfirst:                                   # D9: Buckle from the unloaded base state first; lambda = eigenvalue >= 0
        bk = L.pop()
        L.insert(len(L) - 1, bk.replace('%d, %s, , , \n' % (a.numeigen, a.mineig), '%d, 0., , , \n' % a.numeigen))
    info['buckle_first'] = bfirst; info['lambda_offset'] = 0.0 if bfirst else 1.0
    with open(J('.inp'), 'w') as f:
        f.write(''.join(L))
    np.savez_compressed(J('_lw.npz'), void_face_cen=fcen[void_face], void_face_area=farea[void_face],
                        thk_cen=cb, thk_t=tb, thk_area=ab)
    info['t_total_s'] = time.time() - T0
    json.dump(info, open(J('_mesh.json'), 'w'), indent=1, default=float)
    print('DONE', json.dumps({k: info[k] for k in ('n_nodes', 'n_elem', 'pad_area', 'minJ_ratio', 'S1_gate', 'S1_pass',
                                                     'mesh_shells', 't_total_s')}, default=float), flush=True)
    sys.exit(0 if info['S1_pass'] else 7)


if __name__ == '__main__':
    main()
