"""a5_mesh.py -- STEP (any frame) -> C3D10 requirement-condition Abaqus input (no CAE, no licence).

  python a5_mesh.py <solid.step> --part {cantilever,lbracket,mbb} --job NAME --outdir DIR
                    [--t tx ty tz] [--scale 1] [--frac 3.5] [--hmin 0.15] [--grade 0.25] [--hglob H]

1. gmsh/OCC import, translate by t (TO frame -> Abaqus frame; 0 for STEPs already in the Abaqus frame).
   Largest volume kept (others reported).  If a pad face extends beyond the Abaqus pad footprint, the footprint
   rectangle is imprinted (OCC fragment) so the loaded area is exact.
2. Pre-mesh (linear tets, h_pre) -> local wall thickness by v1 inward ray casting (a5_common.thickness).
3. Size field: s(x) = min(hglob, min_b [clip(t_b/frac, hmin, hglob) + grade*|x - c_b|]) over boundary triangles b
   (frac = 3.5 -> local size below a third of the local wall), as a gmsh background (PostView) field.  All sizes
   are multiplied by --scale (mesh-convergence levels).
4. Final mesh: 3D Delaunay, optimised, second order (C3D10, mid-side nodes on the geometry).  Quality check:
   min scaled Jacobian of the quadratic elements.
5. .inp: requirement condition (a5_common docstring), steps 'Static' (general, NLGEOM=NO, P0) and 'Buckle'
   (perturbation P0, Lanczos, 10 modes with mu >= -1, i.e. lambda = 1 + mu >= 0).  Contact/floor/step text
   copied from v2/mbb_supports/scripts/mkvar.py (feet = nofric_feet, proc = PB).
Writes DIR/NAME.inp, DIR/NAME_mesh.json, DIR/NAME_premesh_thk.npz.
"""
import argparse, json, os, sys, time
import numpy as np
from scipy.spatial import cKDTree
import gmsh

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from a5_common import PARTS, P0, RHO, E_MOD, NU, pt3, thickness, wpct, boundary

# ----------------------------------------------------------------- text copied from mkvar.py (v2) ---
FLOOR_PART = "*Part, name=Floor\n*End Part\n**  \n"
FLOOR_INST = """*Instance, name=Floor-1, part=Floor
          0.,           0.,          -5.
          0.,           0.,          -5., -0.577350279552042, -0.577350279552042, -4.42264972044796, 119.999999109416
*Node
      1,           0.,           0.,           0.
*Nset, nset=Floor-1-RefPt_, internal
1,
*Surface, type=CYLINDER, name=Floor_Surface
START,        -100.,           0.
 LINE,         100.,           0.
 LINE,         100.,          -5.
 LINE,        -100.,          -5.
 LINE,        -100.,           0.
*Rigid Body, ref node=Floor-1-RefPt_, analytical surface=Floor_Surface
*End Instance
**
"""
CFACES = ((0, 1, 2), (0, 3, 1), (1, 3, 2), (2, 3, 0))           # C3D10 S1..S4 corner nodes (0-based)
EDGE_MID = {(0, 1): 4, (1, 2): 5, (0, 2): 6, (0, 3): 7, (1, 3): 8, (2, 3): 9}
INST = 'PART-1-1'


def face6(f):
    """corner triple -> the 6 local node indices of that C3D10 face"""
    a, b, c = f
    return [a, b, c] + [EDGE_MID[tuple(sorted(e))] for e in ((a, b), (b, c), (a, c))]


def c3d10_detj(X, conn):
    """det J of C3D10 elements at the 4 corners, 6 mid-edges and the centroid (x 6 = volume scale of the linear tet)."""
    pts = [(0, 0, 0), (1, 0, 0), (0, 1, 0), (0, 0, 1), (.5, 0, 0), (.5, .5, 0), (0, .5, 0), (0, 0, .5), (.5, 0, .5),
           (0, .5, .5), (.25, .25, .25)]
    xe = X[conn]                                         # ne x 10 x 3
    out = []
    for (r, s_, t) in pts:
        L = np.array([1 - r - s_ - t, r, s_, t])
        dL = np.array([[-1, -1, -1], [1, 0, 0], [0, 1, 0], [0, 0, 1]], float)
        dN = np.zeros((10, 3))
        for i in range(4):
            dN[i] = (4 * L[i] - 1) * dL[i]
        for (a, b), k in EDGE_MID.items():
            dN[k] = 4 * (L[a] * dL[b] + L[b] * dL[a])
        J = np.einsum('eki,kj->eij', xe, dN)
        out.append(np.linalg.det(J))
    return np.stack(out, 1)


def lines16(labels):
    labels = np.unique(np.asarray(labels, dtype=np.int64))
    return ''.join(', '.join(str(x) for x in labels[i:i + 16]) + '\n' for i in range(0, len(labels), 16))


def _fold_side(P, x, y, a, b):
    """True if a and b lie on the same side of the edge xy (perpendicular components of a-x, b-x w.r.t. xy agree)."""
    d = P[y] - P[x]; d = d / max(np.linalg.norm(d), 1e-300)
    w = [P[z] - P[x] - d * ((P[z] - P[x]) @ d) for z in (a, b)]
    return float(w[0] @ w[1]) > 0


def fix_folds(occ, vols, ang_tol_deg, max_pass=5):
    """Unfold adjacent planar triangle faces of a faceted B-rep that are folded onto each other.

    A fold is two triangular faces A = (p,q,a), B = (p,q,b) sharing the edge pq whose interior dihedral angle is
    below ang_tol_deg (a and b on the same side of pq, nearly coplanar): their surface meshes overlap and gmsh stops
    with 'Invalid boundary mesh (overlapping facets)'.  In the exporter's decimated marching-cubes shells this is a
    sliver (a nearly on the line through p, q) whose apex sits a few micrometres on the wrong side.  Repair: move
    one fold-edge vertex x in {p,q} to its mirror image across the line (a, y) (y the other edge vertex), which puts
    a and b on opposite sides of the new edge; the x with the smaller displacement that unfolds the pair, turns
    exactly one of A, B (the folded-back facet) to agree with the other and keeps the orientation of every other
    incident triangle is used.  All faces incident to x are rebuilt on the moved point
    (new lines to its neighbours, existing edges reused), the volumes are rebuilt from their surface loops (voids
    kept).  V, E, F of every shell are unchanged (same genus); the volume change is reported.
    Returns (new volume tags, report dict)."""
    import gmsh as g
    rep = dict(passes=[], skipped=[])
    for it in range(max_pass):
        g.model.occ.synchronize()
        loops = {v: occ.getSurfaceLoops(v)[1] for v in vols}
        S = sorted(set(int(s) for v in vols for L in loops[v] for s in L))
        fv, fc = {}, {}
        for s in S:
            fc[s] = [abs(c) for _, c in g.model.getBoundary([(2, s)], oriented=False)]
            fv[s] = sorted(set(p for _, p in g.model.getBoundary([(2, s)], recursive=True, oriented=False)))
        cf, ce, pf = {}, {}, {}
        for s in S:
            for c in fc[s]:
                cf.setdefault(c, []).append(s)
            for p in fv[s]:
                pf.setdefault(p, []).append(s)
        for c in cf:
            ce[c] = tuple(sorted(p for _, p in g.model.getBoundary([(1, c)], oriented=False)))
        edge_of = {e: c for c, e in ce.items()}
        P = {p: np.array(g.model.getValue(0, p, [])) for p in pf}
        nrm = lambda Q: np.cross(Q[1] - Q[0], Q[2] - Q[0])
        moves, touched = [], set()
        for c, f in cf.items():
            if len(f) != 2 or len(ce[c]) != 2 or len(fv[f[0]]) != 3 or len(fv[f[1]]) != 3:
                continue
            p, q = ce[c]
            a, b = [[v for v in fv[s] if v not in (p, q)][0] for s in f]
            d = P[q] - P[p]; d /= max(np.linalg.norm(d), 1e-300)
            w = [P[z] - P[p] - d * ((P[z] - P[p]) @ d) for z in (a, b)]
            w = [z / max(np.linalg.norm(z), 1e-300) for z in w]
            ang = float(np.degrees(np.arccos(np.clip(w[0] @ w[1], -1, 1))))
            if ang >= ang_tol_deg:
                continue
            best = None
            for x, y in ((p, q), (q, p)):
                if x in touched or any(s in touched for s in pf[x]):
                    continue
                u = P[y] - P[a]; u /= max(np.linalg.norm(u), 1e-300)
                r = P[x] - P[a]; xn = P[a] + 2 * u * (r @ u) - r          # mirror of x across line (a, y)
                Pn = dict(P); Pn[x] = xn
                if _fold_side(Pn, x, y, a, b):
                    continue
                ok, nflip = True, 0
                for s in pf[x]:          # incident triangles keep orientation, except the folded-back one of A, B
                    Q0 = [P[v] for v in fv[s]]; Q1 = [Pn[v] for v in fv[s]]
                    n0, n1 = nrm(Q0), nrm(Q1)
                    if len(fv[s]) != 3:
                        ok = False
                    elif n0 @ n1 <= 0:
                        nflip += 1
                        ok = ok and s in f
                ok = ok and nflip == 1
                if ok and (best is None or np.linalg.norm(xn - P[x]) < best[2]):
                    best = (x, xn, float(np.linalg.norm(xn - P[x])))
            if best is None:
                rep['skipped'].append(dict(curve=c, faces=f, angle_deg=ang))
                continue
            moves.append(dict(curve=c, faces=f, angle_deg=ang, point=best[0], xyz_old=P[best[0]].tolist(),
                              xyz_new=best[1].tolist(), displacement_mm=best[2]))
            touched.add(best[0]); touched.update(pf[best[0]])
        rep['passes'].append(dict(n_folds=len(moves), moves=moves[:50]))
        if not moves:
            break
        Vold = sum(occ.getMass(3, v) for v in vols)
        occ.remove([(3, v) for v in vols])                       # non-recursive: faces/edges stay
        repl, old_faces, old_curves, old_pts = {}, [], set(), []
        for m in moves:
            x = m['point']; xn = occ.addPoint(*m['xyz_new'])
            nl = {}
            for s in pf[x]:
                o = [v for v in fv[s] if v != x]
                for v in o:
                    if v not in nl:
                        nl[v] = occ.addLine(xn, v)
                    old_curves.add(edge_of[tuple(sorted((x, v)))])
                cyy = edge_of[tuple(sorted(o))]
                repl[s] = [occ.addPlaneSurface([occ.addCurveLoop([nl[o[0]], cyy, nl[o[1]]])])]
                old_faces.append(s)
            old_pts.append(x)
        occ.remove([(2, s) for s in old_faces]); occ.remove([(1, c) for c in old_curves]); occ.remove([(0, x) for x in old_pts])
        nv = []
        for v in vols:
            sl = [occ.addSurfaceLoop([t for s in L for t in repl.get(int(s), [int(s)])]) for L in loops[v]]
            nv.append(occ.addVolume(sl))
        occ.synchronize()
        rep['passes'][-1]['volume_mm3'] = [Vold, sum(occ.getMass(3, n) for n in nv)]
        vols = nv
    return vols, rep


def drop_flat_tets(X, conn, qtol, max_pass=10, min_comp=10):
    """Flat boundary slivers: tets whose 4 corners are (nearly) coplanar and that touch the boundary (gmsh leaves them
    where coplanar boundary triangles of neighbouring planar B-rep faces span a non-Delaunay quad on a faceted wall;
    with all 4 nodes on the wall the optimiser cannot move them; Abaqus rejects them as 'zero, small, or negative'
    volume).  Shape Q = 6 sqrt2 V / Lmax^3 (1 = regular tet).  Tets with Q < qtol and >= 1 boundary face are removed,
    repeatedly (removal exposes faces that are coplanar with the removed boundary faces to within Q, so the boundary
    moves by <= ~Q Lmax); interior flat tets are kept and counted.  Face-connected components of fewer than min_comp elements left over
    (elements hanging by an edge or node) are then removed too.  Returns (keep mask, report)."""
    x = X[conn[:, :4]]
    V = np.einsum('ij,ij->i', np.cross(x[:, 1] - x[:, 0], x[:, 2] - x[:, 0]), x[:, 3] - x[:, 0]) / 6
    Lm = np.max([np.linalg.norm(x[:, p] - x[:, q], axis=1) for p, q in ((0, 1), (0, 2), (0, 3), (1, 2), (1, 3), (2, 3))], 0)
    Q = np.abs(V) / Lm ** 3 * 6 * np.sqrt(2)
    flat = Q < qtol
    keep = np.ones(len(conn), bool)
    F = np.sort(conn[:, list(CFACES)].reshape(-1, 3), axis=1)          # 4 faces per element, element-major
    _, inv, cnt = np.unique(F, axis=0, return_inverse=True, return_counts=True)
    inv = inv.ravel()
    rep = dict(qtol=qtol, n_flat=int(flat.sum()), passes=[])
    for it in range(max_pass):
        live = np.repeat(keep, 4)
        c = np.bincount(inv[live], minlength=len(cnt))                # current face multiplicity
        nb = (c[inv] == 1).reshape(-1, 4).sum(1)                      # boundary faces per element
        drop = keep & flat & (nb >= 1)
        rep['passes'].append(int(drop.sum()))
        if not drop.any():
            break
        keep &= ~drop
    # elements left joined to the rest only through an edge or a node (all their face neighbours were flat slivers)
    # are rigid-body mechanisms (Abaqus: numerical singularity, Lanczos refuses the Buckle step): drop face-connected
    # components of fewer than min_comp elements
    from scipy.sparse import coo_matrix
    from scipy.sparse.csgraph import connected_components
    el = np.repeat(np.arange(len(conn)), 4); live = np.repeat(keep, 4)
    fi, ei = inv[live], el[live]; o = np.argsort(fi, kind='stable'); fi, ei = fi[o], ei[o]; same = fi[1:] == fi[:-1]
    Adj = coo_matrix((np.ones(int(same.sum())), (ei[:-1][same], ei[1:][same])), shape=(len(conn), len(conn)))
    _, lab = connected_components(Adj, directed=False)
    sz = np.bincount(lab[keep], minlength=lab.max() + 1)
    small = keep & (sz[lab] < min_comp)
    rep['n_dangling_dropped'] = int(small.sum()); rep['vol_dangling_mm3'] = float(np.abs(V[small]).sum())
    keep &= ~small
    rep.update(n_dropped=int((~keep).sum()), vol_dropped_mm3=float(np.abs(V[~keep]).sum()),
               max_Lmax_dropped=float(Lm[~keep].max()) if (~keep).any() else 0.0,
               n_flat_kept_interior=int((keep & flat).sum()), Q_min_kept=float(Q[keep].min()),
               V_min_kept=float(np.abs(V[keep]).min()), centroids=x[~keep].mean(1).round(3).tolist()[:20])
    return keep, rep


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('step'); ap.add_argument('--part', required=True, choices=list(PARTS))
    ap.add_argument('--job', required=True); ap.add_argument('--outdir', required=True)
    ap.add_argument('--t', type=float, nargs=3, default=[0.0, 0.0, 0.0])
    ap.add_argument('--scale', type=float, default=1.0)
    ap.add_argument('--hglob', type=float, default=None)
    ap.add_argument('--frac', type=float, default=3.5)
    ap.add_argument('--hmin', type=float, default=0.15)
    ap.add_argument('--grade', type=float, default=0.25)
    ap.add_argument('--hpre', type=float, default=None)
    ap.add_argument('--numeigen', type=int, default=10)
    ap.add_argument('--mineig', default='-1.')
    ap.add_argument('--band', type=float, default=None, help='selection band [mm] (default 0.6 h_TO)')
    ap.add_argument('--allow-missing-holes', action='store_true', help='skip (and report) a bolt hole whose wall is absent from the kept body '
                    '(a detached preserved boss, dropped as a non-largest body); default: raise')
    ap.add_argument('--occ-heal', type=float, default=0.0, metavar='TOL_MM', help='heal the faceted B-rep on import (OCC fix degenerated/'
                    'small edges/small faces, sew, tolerance TOL_MM) before meshing; default 0 = off')
    ap.add_argument('--keep-all-bodies', action='store_true', help='mesh every body of the STEP (e.g. two load-carrying columns plus '
                    'detached bolt bosses) instead of only the largest; default off. Not combined with the pad imprint.')
    ap.add_argument('--fix-folds', type=float, default=0.0, metavar='DEG', help='faceted B-rep repair: flip the shared edge of '
                    'adjacent planar triangle faces folded onto each other (interior dihedral < DEG), which gmsh rejects as '
                    '"overlapping facets"; volume and shell topology unchanged (see fix_folds). Default 0 = off')
    ap.add_argument('--drop-flat-tets', type=float, default=0.0, metavar='QTOL', help='remove flat boundary sliver tets with '
                    'shape Q = 6 sqrt2 V/Lmax^3 < QTOL (see drop_flat_tets), which Abaqus rejects as zero/small volume; '
                    'e.g. 1e-4; default 0 = off')
    ap.add_argument('--buckle-first', action='store_true', help='write the Buckle (perturbation) step BEFORE Static, so its base '
                    'state is unloaded and Lanczos works on the elastic K (positive definite) with KG from P0: eigenvalue = lambda '
                    'directly (post: --lambda-offset 0; min eigenvalue default 0). Needed when lambda1 < 1 or a near-zero mode makes '
                    'the P0-preloaded K indefinite (Lanczos SINGULAR BLOCK BETA, 0 accepted). Default off (Static then Buckle, lambda = 1 + mu)')
    ap.add_argument('--algo3d', type=int, default=1, help='gmsh Mesh.Algorithm3D for pre-mesh and final mesh (1 Delaunay, '
                    '10 HXT); default 1. Use 10 if the Delaunay refinement cycles (insert/remove loop) on a faceted B-rep')
    ap.add_argument('--threads', type=int, default=int(os.environ.get('SLURM_CPUS_PER_TASK', '4')))
    # ---- probe contact (abaqus_checks C4); all default off, the default .inp is unchanged
    ap.add_argument('--ball', type=float, default=0.0, metavar='R_MM', help='load through a rigid analytical sphere of radius R '
                    'resting on the centre of each load pad (hard contact, PAD surface), P0/n_pad at each sphere RP (-z; RP x, y '
                    'and rotations fixed) instead of the pad pressure; static only (no Buckle). Default 0 = off')
    ap.add_argument('--fin', action='store_true', help='load through one rigid flat fin (analytical plane z = zpad, extruded '
                    'along y, 14 mm wide in x) in hard contact with all PAD faces, P0 at its RP (x, y, rotations fixed); '
                    'MBB test probe (10 mm x 120 mm fin). Static only. Default off')
    ap.add_argument('--fin-r', type=float, default=0.0, metavar='R_MM', help='--fin: rounded fin nose of radius R (cylinder along y '
                    'touching the pads along x = 0) instead of the flat fin; refined along the contact line like --ball. Default 0 = flat')
    ap.add_argument('--mu', type=float, default=0.0, help='probe contact friction coefficient (with --ball/--fin; default 0)')
    ap.add_argument('--contact-h', type=float, default=0.2, help='--ball: element size at the contact point [mm] (not scaled)')
    ap.add_argument('--contact-grade', type=float, default=0.1, help='--ball: size growth away from the contact point [mm/mm]')
    ap.add_argument('--seat', type=float, default=0.005, help='--ball/--fin: probe displacement of the seating step [mm]')
    ap.add_argument('--probe-disp', type=float, default=0.0, metavar='MM', help='--ball: displacement control, probe pushed to '
                    'this depth [mm] (choose above the P0 deflection; delta at F = P0 is interpolated from the per-increment node print); '
                    'default 0 = auto 1.3 c*/P0 + 0.15 mm from the part requirement c*')
    ap.add_argument('--support', choices=['coupling', 'ring', 'ringvox'], default='coupling', help='bolt-hole support: kinematic '
                    'coupling of the hole walls to fixed RPs (default, thesis setup), or the optimiser fixed regions of the R0x problem '
                    '(rf_support.py): ring = nodes inside the closed ring geometry, ringvox = nodes inside the closed fixed voxels. '
                    'Non-coupling modes also take the MBB feet from the problem (one-voxel Tz patches; no floor contact)')
    ap.add_argument('--support-problem', default=None, help='problem JSON (default: registration file entry of the part)')
    ap.add_argument('--support-tol', type=float, default=0.05, help='--support ring/ringvox: geometric tolerance [mm]')
    ap.add_argument('--floor', choices=['contact', 'bilateral'], default='contact', help='MBB feet: frictionless hard contact '
                    'with the rigid floor (default, thesis setup) or bilateral U3 = 0 on the feet face nodes (optimiser condition D3/D25; '
                    'no floor part, no contact)')
    ap.add_argument('--no-buckle', action='store_true', help='omit the Buckle step (implied by --ball/--fin)')
    a = ap.parse_args()
    if a.ball > 0 and a.fin:
        ap.error('--ball and --fin are exclusive')
    G = PARTS[a.part]
    hglob = (a.hglob or G['hglob']) * a.scale
    hmin = a.hmin * a.scale
    hpre = a.hpre or min(G['hglob'], 1.0)
    os.makedirs(a.outdir, exist_ok=True)
    info = dict(step=os.path.abspath(a.step), part=a.part, job=a.job, t=a.t, scale=a.scale, hglob=hglob, hmin=hmin,
                frac=a.frac, grade=a.grade, hpre=hpre, gmsh=gmsh.__version__)
    T0 = time.time()

    gmsh.initialize()
    gmsh.option.setNumber('General.Terminal', 1)
    gmsh.option.setNumber('General.NumThreads', a.threads)
    gmsh.option.setString('Geometry.OCCTargetUnit', 'MM')
    occ = gmsh.model.occ
    if a.occ_heal > 0:
        for k_ in ('Geometry.OCCFixDegenerated', 'Geometry.OCCFixSmallEdges', 'Geometry.OCCFixSmallFaces', 'Geometry.OCCSewFaces', 'Geometry.OCCMakeSolids'):
            gmsh.option.setNumber(k_, 1)
        gmsh.option.setNumber('Geometry.Tolerance', a.occ_heal)
    occ.importShapes(a.step)
    occ.synchronize()
    vols = gmsh.model.getEntities(3)
    if any(a.t):
        occ.translate(vols, *a.t); occ.synchronize()
    vm = [(v, occ.getMass(3, v[1])) for v in vols]
    vm.sort(key=lambda z: -z[1])
    info['bodies_volume_mm3'] = [m for _, m in vm]
    if len(vm) > 1 and not a.keep_all_bodies:
        occ.remove([v for v, _ in vm[1:]], recursive=True); occ.synchronize()
    vol = vm[0][0][1]
    VL = [v for v, _ in vm] if a.keep_all_bodies else [vm[0][0]]
    VT = -1 if a.keep_all_bodies else vol          # element-query tag: all volumes or the kept one
    vmass = sum(m for _, m in vm) if a.keep_all_bodies else vm[0][1]
    if a.fix_folds > 0:
        VLn, info['fix_folds'] = fix_folds(occ, [v for _, v in VL], a.fix_folds)
        VL = [(3, v) for v in VLn]; vol = VLn[0]; VT = -1 if a.keep_all_bodies else vol
        vnew = sum(occ.getMass(3, v) for v in VLn)
        info['fix_folds'].update(volume_before_mm3=vmass, volume_after_mm3=vnew, volume_change_rel=vnew / vmass - 1)
        print('fix_folds', json.dumps(info['fix_folds'], default=float), flush=True)
        vmass = vnew
    info['volume_geom_mm3'] = vmass
    info['mass_geom_g'] = vmass * RHO * 1e6
    bb = gmsh.model.getBoundingBox(-1, -1) if a.keep_all_bodies else gmsh.model.getBoundingBox(3, vol)
    info['bbox'] = list(bb)

    # ---- pad footprint: imprint if a top face in the pad plane crosses a footprint edge
    def plane_surfs(z0):
        out = []
        for d, s in gmsh.model.getBoundary(VL, oriented=False):
            x0, y0, zz0, x1, y1, zz1 = gmsh.model.getBoundingBox(2, s)
            if abs(zz0 - z0) < 1e-3 and abs(zz1 - z0) < 1e-3:
                out.append((s, (x0, y0, x1, y1)))
        return out
    tol = 1e-3
    need = False
    for (x0, x1, y0, y1) in G['pads']:
        for s, (sx0, sy0, sx1, sy1) in plane_surfs(G['zpad']):
            overlap = sx0 < x1 - tol and sx1 > x0 + tol and sy0 < y1 - tol and sy1 > y0 + tol
            inside = sx0 >= x0 - tol and sx1 <= x1 + tol and sy0 >= y0 - tol and sy1 <= y1 + tol
            if overlap and not inside:
                need = True
    info['pad_imprint'] = need
    if need and a.keep_all_bodies:
        raise RuntimeError('pad imprint needed: --keep-all-bodies not supported with imprint')
    if need:
        rects = [(2, occ.addRectangle(x0, y0, G['zpad'], x1 - x0, y1 - y0)) for (x0, x1, y0, y1) in G['pads']]
        occ.fragment([(3, vol)], rects); occ.synchronize()
        vol = gmsh.model.getEntities(3)[0][1]; VL = [(3, vol)]; VT = vol
        bnd = set(s for _, s in gmsh.model.getBoundary([(3, vol)], oriented=False))
        stray = [(2, s) for _, s in gmsh.model.getEntities(2) if s not in bnd]
        if stray:
            occ.remove(stray, recursive=True); occ.synchronize()
        info['n_volumes_after_imprint'] = len(gmsh.model.getEntities(3))
    info['n_faces'] = len(gmsh.model.getBoundary(VL, oriented=False))
    info['t_import_s'] = time.time() - T0

    # ---- pre-mesh and thickness
    for k, v in (('Mesh.MeshSizeMax', hpre), ('Mesh.MeshSizeMin', 0.25 * hpre), ('Mesh.MeshSizeFromCurvature', 0),
                 ('Mesh.Algorithm', 6), ('Mesh.Algorithm3D', a.algo3d), ('Mesh.Optimize', 0)):
        gmsh.option.setNumber(k, v)
    gmsh.model.mesh.generate(3)
    ntag, xyz, _ = gmsh.model.mesh.getNodes()
    Xp = xyz.reshape(-1, 3)
    t2i = np.full(int(ntag.max()) + 1, -1); t2i[ntag.astype(np.int64)] = np.arange(len(ntag))
    et, eg, en = gmsh.model.mesh.getElements(3, VT)
    conn_p = t2i[np.asarray(en[list(et).index(4)], dtype=np.int64).reshape(-1, 4)]
    T1 = time.time()
    cen, area, thk, _ = thickness(Xp, conn_p)
    ok = np.isfinite(thk)
    info['premesh'] = dict(n_tet=int(len(conn_p)), n_tri=int(len(thk)), no_hit=int((~ok).sum()), t_s=time.time() - T1)
    info['thk_premesh'] = {('p%g' % q): wpct(thk[ok], area[ok], q) for q in (0.5, 1, 2, 5, 10, 50)}
    info['thk_premesh']['min'] = float(thk[ok].min())
    np.savez_compressed(os.path.join(a.outdir, a.job + '_premesh_thk.npz'), cen=cen, area=area, t=thk)

    # ---- size field on the pre-mesh nodes
    sb = np.where(ok, np.clip(thk / a.frac * a.scale, hmin, hglob), hglob)
    thin = sb < hglob - 1e-12
    S = np.full(len(Xp), hglob)
    if thin.any():
        tr = cKDTree(cen[thin]); k = int(min(32, thin.sum()))
        d, i = tr.query(Xp, k=k)
        d = d.reshape(len(Xp), -1); i = i.reshape(len(Xp), -1)
        S = np.minimum(hglob, (sb[thin][i] + a.grade * d).min(axis=1))
    info['size_field'] = dict(min=float(S.min()), max=float(S.max()), thin_area_frac=float(area[thin].sum() / area.sum()),
                              floor_area_frac=float(area[ok & (thk / a.frac * a.scale < hmin)].sum() / area.sum()))
    c = conn_p
    data = np.concatenate([Xp[c][:, :, 0], Xp[c][:, :, 1], Xp[c][:, :, 2], S[c]], axis=1).ravel()
    view = gmsh.view.add('size')
    gmsh.view.addListData(view, 'SS', len(c), data.tolist())
    gmsh.model.mesh.clear()
    fld = gmsh.model.mesh.field.add('PostView')
    gmsh.model.mesh.field.setNumber(fld, 'ViewTag', view)
    hmin_mesh = hmin
    if a.ball > 0 or (a.fin and a.fin_r > 0):   # C4: local refinement at the contact points (ball) or line (rounded fin)
        fl = [fld]
        if a.fin:
            f = gmsh.model.mesh.field.add('MathEval')
            gmsh.model.mesh.field.setString(f, 'F', '%.6g + %.6g*Sqrt(x^2+(z-(%.6g))^2)' % (a.contact_h, a.contact_grade, G['zpad']))
            fl.append(f)
        for (x0, x1, y0, y1) in (G['pads'] if a.ball > 0 else []):
            f = gmsh.model.mesh.field.add('MathEval')
            gmsh.model.mesh.field.setString(f, 'F', '%.6g + %.6g*Sqrt((x-(%.6g))^2+(y-(%.6g))^2+(z-(%.6g))^2)'
                                            % (a.contact_h, a.contact_grade, 0.5 * (x0 + x1), 0.5 * (y0 + y1), G['zpad']))
            fl.append(f)
        fmin = gmsh.model.mesh.field.add('Min')
        gmsh.model.mesh.field.setNumbers(fmin, 'FieldsList', fl)
        gmsh.model.mesh.field.setAsBackgroundMesh(fmin)
        hmin_mesh = min(hmin, a.contact_h)
        info['contact_refine'] = dict(h=a.contact_h, grade=a.contact_grade)
    else:
        gmsh.model.mesh.field.setAsBackgroundMesh(fld)
    for k, v in (('Mesh.MeshSizeExtendFromBoundary', 0), ('Mesh.MeshSizeFromPoints', 0), ('Mesh.MeshSizeFromCurvature', 0),
                 ('Mesh.MeshSizeMax', hglob), ('Mesh.MeshSizeMin', hmin_mesh), ('Mesh.Optimize', 1),
                 ('Mesh.ElementOrder', 1), ('Mesh.SecondOrderLinear', 0)):
        gmsh.option.setNumber(k, v)
    T2 = time.time()
    gmsh.model.mesh.generate(3)
    gmsh.model.mesh.setOrder(2)
    info['t_mesh_s'] = time.time() - T2
    et, eg, en = gmsh.model.mesh.getElements(3, VT)
    k10 = list(et).index(11)
    etags = np.asarray(eg[k10], dtype=np.int64)
    q = np.asarray(gmsh.model.mesh.getElementQualities(etags.tolist(), 'minSJ'))
    info['minSJ'] = dict(min=float(q.min()), p01=float(np.percentile(q, 0.1)), n_le0=int((q <= 0).sum()))
    ntag, xyz, _ = gmsh.model.mesh.getNodes()
    gmsh.finalize()

    # ---- C3D10 connectivity in Abaqus order, positive orientation
    X0 = xyz.reshape(-1, 3)
    conn = np.asarray(en[k10], dtype=np.int64).reshape(-1, 10)
    used = np.unique(conn)
    t2i = np.full(int(ntag.max()) + 1, -1); t2i[ntag.astype(np.int64)] = np.arange(len(ntag))
    X = X0[t2i[used]]
    lab = np.full(int(used.max()) + 1, -1); lab[used] = np.arange(len(used))
    conn = lab[conn]                                   # 0-based into X
    x = X[conn]
    perm = [0, 1, 2, 3]
    for (p_, q_), slot in sorted(EDGE_MID.items(), key=lambda z: z[1]):
        mid = 0.5 * (x[:, p_] + x[:, q_])
        dist = np.stack([np.linalg.norm(x[:, j] - mid, axis=1) for j in range(4, 10)], 1)
        best = np.bincount(dist.argmin(1), minlength=6)
        perm.append(4 + int(best.argmax()))
    conn = conn[:, perm]
    x = X[conn]
    det = np.einsum('ij,ij->i', np.cross(x[:, 1] - x[:, 0], x[:, 2] - x[:, 0]), x[:, 3] - x[:, 0])
    flip = det < 0
    if flip.any():   # swap corners 1,2 and the mid-side nodes accordingly
        sw = [0, 2, 1, 3, 6, 5, 4, 7, 9, 8]
        conn[flip] = conn[flip][:, sw]
    info['n_flipped'] = int(flip.sum()); info['tet10_perm'] = perm
    if a.drop_flat_tets > 0:      # flat (near-zero-volume) tets left by gmsh on faceted planar walls
        keep, info['flat_tets_dropped'] = drop_flat_tets(X, conn, a.drop_flat_tets)
        print('drop_flat_tets', json.dumps(info['flat_tets_dropped']), flush=True)
        if not keep.all():
            conn, det = conn[keep], det[keep]
            used = np.unique(conn); lab = np.full(len(X), -1); lab[used] = np.arange(len(used))
            X = X[used]; conn = lab[conn]
    # straighten the mid-side nodes of quadratic elements with a non-positive Jacobian (gmsh's high-order optimiser
    # aborts on some spline B-reps); repeated until every element is valid at its 11 check points
    info['straightened'] = []
    for it in range(5):
        dj = c3d10_detj(X, conn)
        bad = (dj <= 0.02 * np.abs(det)[:, None] / 1.0).any(1)
        info['straightened'].append(int(bad.sum()))
        if not bad.any():
            break
        for (p_, q_), slot in EDGE_MID.items():
            X[conn[bad, slot]] = 0.5 * (X[conn[bad, p_]] + X[conn[bad, q_]])
    info['minJ_ratio_final'] = float((c3d10_detj(X, conn) / np.abs(det)[:, None]).min())
    vol_e = np.abs(det) / 6.0
    info['n_nodes'] = int(len(X)); info['n_elem'] = int(len(conn))
    info['volume_linear_mm3'] = float(vol_e.sum())

    # ---- boundary faces (element, face id), node sets
    F, O = boundary(conn[:, :4])   # only for completeness; we need element ids, so redo with ids:
    allf = np.array([[conn[:, f[0]], conn[:, f[1]], conn[:, f[2]]] for f in CFACES]).transpose(2, 0, 1)  # ne,4,3
    key = np.sort(allf.reshape(-1, 3), axis=1)
    _, inv, cnt = np.unique(key, axis=0, return_inverse=True, return_counts=True)
    isb = (cnt[inv.ravel()] == 1).reshape(-1, 4)
    be, bf = np.nonzero(isb)                       # boundary: element index, face index 0..3
    fn = np.array([face6(f) for f in CFACES])      # 4 x 6 local indices
    bnodes6 = conn[be[:, None], fn[bf]]            # nb x 6 node indices
    Xc = X[bnodes6[:, :3]]
    farea = 0.5 * np.linalg.norm(np.cross(Xc[:, 1] - Xc[:, 0], Xc[:, 2] - Xc[:, 0]), axis=1)
    bnd_nodes = np.unique(bnodes6)

    # outward unit normals and centroids of the boundary faces (opposite corner tells the inside)
    OPP = np.array([3, 2, 0, 1])
    nrm = np.cross(Xc[:, 1] - Xc[:, 0], Xc[:, 2] - Xc[:, 0])
    nrm /= np.linalg.norm(nrm, axis=1, keepdims=True) + 1e-30
    fcen = Xc.mean(1)
    inside = X[conn[be, OPP[bf]]]
    nrm *= np.where(np.einsum('ij,ij->i', inside - fcen, nrm) > 0, -1.0, 1.0)[:, None]
    band = a.band if a.band is not None else 0.6 * G['h_TO']   # faceted exports: walls within ~h/2 of the primitive
    info['select_band_mm'] = band
    sets, surfs = {}, {}
    # holes: boundary faces in the hole span, near the axis, with a radial normal
    ax = G['axis']; o = [i for i in range(3) if i != ax]; z0, z1 = G['span']
    info['holes'] = []; info['holes_skipped'] = []; hact = []
    for hi, cc in enumerate(G['holes']):
        along = fcen[:, ax]
        rho = np.hypot(fcen[:, o[0]] - cc[0], fcen[:, o[1]] - cc[1])
        m = (along > z0 - 1e-3) & (along < z1 + 1e-3) & (rho < G['r'] + 1.5) & (np.abs(nrm[:, ax]) < 0.7)
        if not m.any():
            if a.allow_missing_holes:
                info['holes_skipped'].append(dict(centre=cc, dropped_bodies_volume_mm3=info['bodies_volume_mm3'][1:]))
                print('WARNING: no hole wall faces near %s: hole skipped (--allow-missing-holes)' % (cc,))
                continue
            raise RuntimeError('no hole wall faces near %s' % (cc,))
        hact.append(hi)
        rdet = float(rho[m].min())
        sel = m & (rho < rdet + band)
        sets['HOLE_%d' % len(hact)] = np.unique(bnodes6[sel])
        rn = np.hypot(X[sets['HOLE_%d' % len(hact)], o[0]] - cc[0], X[sets['HOLE_%d' % len(hact)], o[1]] - cc[1])
        info['holes'].append(dict(centre=cc, r_detected=rdet, r_nodes=[float(rn.min()), float(rn.max())],
                                  n_nodes=int(len(rn)), wall_area=float(farea[sel].sum()),
                                  area_nominal=float(2 * np.pi * rdet * (z1 - z0))))
    # pads: upward faces within the footprint and within band of the pad plane
    infoot = np.zeros(len(be), bool)
    for (x0, x1, y0, y1) in G['pads']:
        xc, yc = X[bnodes6[:, :3], 0], X[bnodes6[:, :3], 1]
        infoot |= ((xc > x0 - 1e-3) & (xc < x1 + 1e-3) & (yc > y0 - 1e-3) & (yc < y1 + 1e-3)).all(1)
    pf = infoot & (nrm[:, 2] > 0.9) & (np.abs(fcen[:, 2] - G['zpad']) < band)
    surfs['PAD'] = pf
    if a.ball > 0:   # ball contact slave: pad faces within 0.6 R of a ball axis (the analytical sphere is extended beyond its
        # profile ends, so pad nodes outside its footprint would be seen as severely overclosed)
        for k, (x0, x1, y0, y1) in enumerate(G['pads']):
            near = np.hypot(fcen[:, 0] - 0.5 * (x0 + x1), fcen[:, 1] - 0.5 * (y0 + y1)) < 0.6 * a.ball
            surfs['PAD_BALL%d' % (k + 1)] = pf & near
    sets['PAD_N'] = np.unique(bnodes6[pf])
    pad_area = float(farea[pf].sum())
    info['pad_area'] = pad_area; info['pad_area_nominal'] = G['pad_area']
    info['pad_area_projected'] = float((farea[pf] * nrm[pf, 2]).sum())
    info['pad_z_range'] = [float(fcen[pf, 2].min()), float(fcen[pf, 2].max())]
    info['pad_pressure'] = P0 / pad_area
    if G['feet']:
        ff = (nrm[:, 2] < -0.9) & (np.abs(fcen[:, 2] - G['feet_z']) < band) & (np.abs(X[bnodes6[:, :3], 0]) < G['feet_xmax']).all(1)
        surfs['FEET_SURF'] = ff
        sets['FEET_FACES'] = np.unique(bnodes6[ff])
        info['feet_area'] = float(farea[ff].sum())
        info['feet_bbox'] = [X[sets['FEET_FACES']].min(0).tolist(), X[sets['FEET_FACES']].max(0).tolist()]
        info['zmin_all'] = float(X[:, 2].min())

    sup = []
    if a.support != 'coupling':
        import rf_support
        reg = json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)), '..', '..', 'results', 'a2a3', 'r0x_registration.json')))['parts'][a.part]
        prob = a.support_problem or reg['problem_file']
        sup = rf_support.node_sets(prob, reg['t_mm'], reg['h_mm'], X, mode=a.support, tol_mm=a.support_tol)
        info['support'] = dict(mode=a.support, problem=prob, t_mm=reg['t_mm'], h_mm=reg['h_mm'], tol_mm=a.support_tol, regions=[])
        info['support']['skipped'] = [S['region'] for S in sup if not len(S['idx'])]
        if info['support']['skipped']:
            assert a.allow_missing_holes, 'support regions select no node: %s' % info['support']['skipped']
            print('WARNING: support regions with no node skipped (--allow-missing-holes):', info['support']['skipped'])
        sup = [S for S in sup if len(S['idx'])]
        for S in sup:
            sets[S['name']] = S['idx']
            info['support']['regions'].append(dict({k: v for k, v in S.items() if k != 'idx'}, n_nodes=int(len(S['idx'])),
                                                   bbox=[X[S['idx']].min(0).tolist(), X[S['idx']].max(0).tolist()]))
            print('support', S['name'], S['region'], 'dofs', S['dofs'], 'nodes', len(S['idx']))
        hact = []    # no hole coupling
    # ---- write .inp
    L = []
    L.append('*Heading\n** A5 pipeline: %s  part %s  scale %g\n*Preprint, echo=NO, model=NO, history=NO, contact=NO\n' % (a.job, a.part, a.scale))
    L.append('**\n** PARTS\n**\n')
    contact_floor = G['feet'] and a.floor == 'contact' and a.support == 'coupling'
    info['floor'] = a.floor if G['feet'] else None
    if contact_floor:
        L.append(FLOOR_PART)
    probe = 'ball' if a.ball > 0 else ('fin' if a.fin else None)
    assert not (probe and G['feet'] and a.floor != 'contact'), '--floor bilateral is not combined with --ball/--fin'
    prb = []          # probe instances: (name, RP xyz)
    if probe == 'ball':
        prb = [('Ball-%d' % (k + 1), (0.5 * (x0 + x1), 0.5 * (y0 + y1), G['zpad'] + a.ball)) for k, (x0, x1, y0, y1) in enumerate(G['pads'])]
        L.append('*Part, name=Ball\n*End Part\n**  \n')
    elif probe == 'fin':
        prb = [('Fin-1', (0.0, 0.0, G['zpad']))]
        L.append('*Part, name=Fin\n*End Part\n**  \n')
    if probe:
        info['probe'] = dict(type=probe, R=a.ball if probe == 'ball' else a.fin_r, mu=a.mu, seat=a.seat, rp=[list(c) for _, c in prb])
    L.append('*Part, name=PART-1\n*End Part\n**\n** ASSEMBLY\n**\n*Assembly, name=Assembly\n**\n')
    L.append('*Instance, name=%s, part=PART-1\n*Node\n' % INST)
    L.append(''.join('%d, %.9g, %.9g, %.9g\n' % (i + 1, *X[i]) for i in range(len(X))))
    L.append('*Element, type=C3D10\n')
    L.append(''.join('%d, %s\n' % (e + 1, ', '.join(str(n + 1) for n in conn[e])) for e in range(len(conn))))
    L.append('*Nset, nset=ALLN, generate\n1, %d, 1\n*Elset, elset=ALLE, generate\n1, %d, 1\n' % (len(X), len(conn)))
    L.append('*Solid Section, elset=ALLE, material=PA11_MJF_XY\n,\n*End Instance\n**\n')
    if contact_floor:
        L.append(FLOOR_INST)
    for nm, (xc, yc, zc) in prb:
        if probe == 'ball':   # lower hemisphere profile in (r, z), (R,0) -> (0,-R): outward normal (checked: the reverse
            # direction reports overclosures equal to the distance to the sphere).
            # placed by the instance translation, surface about the local z axis (global axis points were misplaced, run c4c)
            L.append('*Instance, name=%s, part=Ball\n %.9g, %.9g, %.9g\n*Node\n      1, 0., 0., 0.\n*Nset, nset=%s-RefPt_, internal\n1,\n'
                     '*Surface, type=REVOLUTION, name=Probe_Surface\n 0., 0., 0., 0., 0., 1.\n'
                     'START, %.9g, 0.\n CIRCL, 0., %.9g, 0., 0.\n*Rigid Body, ref node=%s-RefPt_, analytical surface=Probe_Surface\n'
                     '*End Instance\n**\n' % (nm, xc, yc, zc, nm, a.ball, -a.ball, nm))
        else:                 # local (x, y, z) -> global (x, z - zpad, -y) by +90 deg about x; outward normal on the left
            r = a.fin_r
            prof = ('START, 7., 0.\n LINE, -7., 0.\n LINE, -7., 10.\n LINE, 7., 10.\n LINE, 7., 0.\n' if r <= 0 else   # flat
                    'START, %.9g, %.9g\n CIRCL, 0., 0., 0., %.9g\n CIRCL, %.9g, %.9g, 0., %.9g\n LINE, %.9g, %.9g\n'   # round nose
                    ' LINE, %.9g, %.9g\n LINE, %.9g, %.9g\n' % (r, r, r, -r, r, r, -r, r + 10, r, r + 10, r, r))
            L.append('*Instance, name=%s, part=Fin\n          0.,           0., %.9g\n          0.,           0., %.9g, '
                     '1., 0., %.9g, 90.\n*Node\n      1, 0., 0., 0.\n*Nset, nset=%s-RefPt_, internal\n1,\n' % (nm, zc, zc, zc, nm)
                     + '*Surface, type=CYLINDER, name=Probe_Surface\n' + prof
                     + '*Rigid Body, ref node=%s-RefPt_, analytical surface=Probe_Surface\n*End Instance\n**\n' % nm)
    nh = len(hact)    # active holes only (all of them unless --allow-missing-holes skipped one); RP/set numbers are 1..nh in order
    if nh: L.append('*Node\n' + ''.join('%d, %.9g, %.9g, %.9g\n' % (k + 1, *pt3(G, G['holes'][hact[k]], 0.5 * (z0 + z1))) for k in range(nh)))
    for k in range(nh):
        L.append('*Nset, nset=RP_HOLE%d\n%d,\n' % (k + 1, k + 1))
    if nh: L.append('*Nset, nset=RP_ALL\n' + ', '.join(str(k + 1) for k in range(nh)) + '\n')
    for name, labs in sets.items():
        L.append('*Nset, nset=%s, instance=%s\n' % (name, INST) + lines16(labs + 1))
    for name, m in surfs.items():
        for fi in range(4):
            mm = m & (bf == fi)
            if mm.any():
                L.append('*Elset, elset=_%s_S%d, internal, instance=%s\n' % (name, fi + 1, INST) + lines16(be[mm] + 1))
        L.append('*Surface, type=ELEMENT, name=%s\n' % name)
        for fi in range(4):
            if (m & (bf == fi)).any():
                L.append('_%s_S%d, S%d\n' % (name, fi + 1, fi + 1))
    if contact_floor:
        L.append('*Nset, nset=FLOOR_RP, instance=Floor-1\n 1,\n')
    for k, (nm, _) in enumerate(prb):
        L.append('*Nset, nset=PROBE_RP%d, instance=%s\n 1,\n' % (k + 1, nm))
    for k in range(nh):
        L.append('*Surface, type=NODE, name=BOLT_%d_CNS_, internal\nHOLE_%d, 1.\n' % (k + 1, k + 1))
        L.append('** Constraint: Bolt%d\n*Coupling, constraint name=Bolt%d, ref node=RP_HOLE%d, surface=BOLT_%d_CNS_\n*Kinematic\n'
                 % (k + 1, k + 1, k + 1, k + 1))
    L.append('*End Assembly\n**\n** MATERIALS\n**\n*Material, name=PA11_MJF_XY\n*Density\n%g,\n*Elastic\n%g, %g\n' % (RHO, E_MOD, NU))
    bcs = ['RP_ALL, ENCASTRE'] if nh else []
    contact = ''
    if G['feet'] and not contact_floor and a.support == 'coupling':
        bcs.append('FEET_FACES, 3, 3')
    for S in sup:
        d = S['dofs']
        bcs += ['%s, 1, 3' % S['name']] if d == [1, 2, 3] else ['%s, %d, %d' % (S['name'], x, x) for x in d]
    if contact_floor:
        bcs.append('FLOOR_RP, ENCASTRE')
        L.append('**\n** INTERACTION PROPERTIES\n**\n*Surface Interaction, name=Floor_Contact\n1.,\n*Friction\n 0.,\n'
                 '*Surface Behavior, pressure-overclosure=HARD\n')
        contact = ('**\n** INTERACTIONS\n**\n*Contact\n*Contact Inclusions\nFEET_SURF, Floor-1.Floor_Surface\n'
                   '*Contact Property Assignment\n ,  , Floor_Contact\n')
    if probe:
        L.append('**\n*Surface Interaction, name=Probe_Contact\n1.,\n*Friction\n %g,\n*Surface Behavior, %spressure-overclosure=HARD\n'
                 % (a.mu, 'augmented Lagrange, ' if probe == 'ball' else ''))   # node-to-surface on C3D10 faces needs it
        incl = ''.join('PAD, %s.Probe_Surface\n' % nm for nm, _ in prb)
        assn = ''.join('PAD, %s.Probe_Surface, Probe_Contact\n' % nm for nm, _ in prb)
        if probe == 'ball':   # small-sliding contact pair per ball (consistent with NLGEOM=NO: normals fixed in the reference
            # configuration; finite-sliding pairs and general contact chattered/stalled, runs c4d, c4e); floor stays in general contact
            pairs = ''.join('*Contact Pair, interaction=Probe_Contact, small sliding\nPAD_BALL%d, %s.Probe_Surface\n' % (k + 1, nm)
                            for k, (nm, _) in enumerate(prb))
            contact = ('**\n** INTERACTIONS\n**\n' + pairs + ('*Contact\n*Contact Inclusions\nFEET_SURF, Floor-1.Floor_Surface\n'
                       '*Contact Property Assignment\n ,  , Floor_Contact\n' if G['feet'] else ''))
        elif G['feet']:
            contact = ('**\n** INTERACTIONS\n**\n*Contact\n*Contact Inclusions\nFEET_SURF, Floor-1.Floor_Surface\n' + incl
                       + '*Contact Property Assignment\n ,  , Floor_Contact\n' + assn)
        else:
            contact = '**\n** INTERACTIONS\n**\n*Contact\n*Contact Inclusions\n' + incl + '*Contact Property Assignment\n' + assn
    L.append('**\n** BOUNDARY CONDITIONS\n**\n*Boundary\n' + '\n'.join(bcs) + '\n')
    L.append(contact)
    p = info['pad_pressure']
    if probe:   # seat each probe by a small displacement, then load P0/n at the RPs (seat BC released)
        npb = len(prb)
        fix = ''.join('PROBE_RP%d, 1, 2\nPROBE_RP%d, 4, 6\n' % (k + 1, k + 1) for k in range(npb))
        L.append('** ----------------------------------------------------------------\n'
                 '*Step, name=Seat, nlgeom=NO, inc=200\n*Static\n1., 1., 1e-05, 1.\n*Boundary\n' + fix
                 + ''.join('PROBE_RP%d, 3, 3, %.9g\n' % (k + 1, -a.seat) for k in range(npb))
                 + '*Output, field\n*Node Output\nU, RF\n*End Step\n')
        if probe == 'ball':   # displacement control (load control chatters at the growing contact patch, run c4c)
            dz = a.probe_disp if a.probe_disp > 0 else 1.3 * G['cstar'] / P0 + 0.15
            info['probe']['disp'] = dz
            # 4 increments of 0.25 (P0 near 0.77 of the step; delta at P0 interpolated), up to 50 severe-discontinuity
            # iterations per increment (contact status changes at the growing patch; small increments cost ~8 min each)
            drive = ('*Static\n0.25, 1., 1e-06, 0.25\n*Controls, parameters=time incrementation\n , , , , , , 50\n'
                     '*Boundary, op=NEW\n' + '\n'.join(bcs) + '\n' + fix
                     + ''.join('PROBE_RP%d, 3, 3, %.9g\n' % (k + 1, -dz) for k in range(npb)))
        else:
            drive = ('*Static\n0.1, 1., 1e-05, 0.25\n*Boundary, op=NEW\n' + '\n'.join(bcs) + '\n' + fix
                     + '*Cload\n' + ''.join('PROBE_RP%d, 3, %.10g\n' % (k + 1, -P0 / npb) for k in range(npb)))
        L.append('** ----------------------------------------------------------------\n'
                 '*Step, name=Static, nlgeom=NO, inc=400\n' + drive
                 + ''.join('*Node Print, nset=PROBE_RP%d\nU1, U2, U3, RF3, CF3\n' % (k + 1) for k in range(npb))
                 + '*Restart, write, frequency=0\n*Output, field\n*Node Output\nCF, RF, U\n'
                 '*Element Output, directions=YES\nE, EVOL, S, COORD\n*Contact Output\nCDISP, CSTRESS, CFORCE, CSTATUS\n'
                 '*Output, history\n*Node Output, nset=PROBE_RP1\nU3, RF3, CF3\n'
                 '*Energy Output\nALLWK, ALLSE, ALLIE, ALLFD, ALLPD\n*End Step\n')
        info['no_buckle'] = True
        with open(os.path.join(a.outdir, a.job + '.inp'), 'w') as f:
            f.write(''.join(L))
        info['t_total_s'] = time.time() - T0
        json.dump(info, open(os.path.join(a.outdir, a.job + '_mesh.json'), 'w'), indent=1, default=float)
        print(json.dumps({k: info[k] for k in ('n_nodes', 'n_elem', 'pad_area', 'minSJ', 'probe', 't_total_s')}, default=float))
        return
    L_static = len(L)
    L.append('** ----------------------------------------------------------------\n'
             '*Step, name=Static, nlgeom=NO, inc=200\n*Static\n1., 1., 1e-05, 1.\n'
             '*Dsload\nPAD, P, %.10g\n' % p
             + '*Restart, write, frequency=0\n*Output, field\n*Node Output\nCF, RF, U\n'
             '*Element Output, directions=YES\nE, EVOL, S, COORD\n'
             + ('*Contact Output\nCDISP, CSTRESS, CFORCE, CSTATUS\n' if contact else '')
             + '*Output, history\n*Energy Output\nALLWK, ALLSE, ALLIE, ALLFD, ALLPD\n*End Step\n')
    if a.no_buckle:
        info['no_buckle'] = True
    lc = ''.join('*Boundary, op=NEW, load case=%d\n' % k + '\n'.join(bcs) + '\n' for k in (1, 2))
    L.append('** ----------------------------------------------------------------\n'
             '*Step, name=Buckle, nlgeom=NO, perturbation\n*Buckle, eigensolver=lanczos\n%d, %s, , , \n' % (a.numeigen, ('0.' if a.buckle_first and a.mineig == '-1.' else a.mineig))
             + lc + '*Dsload, op=NEW\nPAD, P, %.10g\n' % p
             + '*Restart, write, frequency=0\n*Output, field\n*Node Output\nU\n*End Step\n')
    if a.no_buckle:
        L.pop()
    elif a.buckle_first:   # Buckle (unloaded base state) before Static; lambda = eigenvalue
        L.insert(L_static, L.pop())
        info['buckle_first'] = True
    with open(os.path.join(a.outdir, a.job + '.inp'), 'w') as f:
        f.write(''.join(L))
    info['t_total_s'] = time.time() - T0
    json.dump(info, open(os.path.join(a.outdir, a.job + '_mesh.json'), 'w'), indent=1, default=float)
    print(json.dumps({k: info[k] for k in ('n_nodes', 'n_elem', 'pad_area', 'minSJ', 'thk_premesh', 'size_field', 't_total_s')}, default=float))


if __name__ == '__main__':
    main()
