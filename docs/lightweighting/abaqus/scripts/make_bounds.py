"""make_bounds.py <runs_dir> <base_tag> {min,max} -- S5 support bounds (brief S5; Cantilever and L-bracket only, D17).

chapter4 models/build.py add_supports on this study's mesh; only the bolt support of the base deck changes:
  min : DISTRIBUTING coupling, LINEAR weighting, of the hole walls to the encastred RPs. Uses ELEMENT-based surfaces as
        chapter4 does, so nodes are weighted by tributary area (a node-based surface would weight by node count);
  max : KINEMATIC coupling of the hole walls plus the washer annulus (OD 16 mm) on chapter4's washer side
        (Cantilever x = 5, L-bracket z = 190). The mesh has no edge at r = 8, so annulus nodes are those with r <= 8 mm.
Steps as for every non-contact row (redeck.py: Buckle first, minimum eigenvalue 1, then Static).
Checks: hole-wall area against the base row's mesh json (1 %); annulus nodes cover the ring; areas go to the mesh json."""
import json, os, re, sys
import numpy as np
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'vendor_ch4', 'a5'))
from a5_common import PARTS
import a5_mesh as A5
WASHER_R = 8.0; WASHER_PLANE = {'cantilever': 5.0, 'lbracket': 190.0}        # build.py GEO / WASHER_R
PLANE_TOL = 0.05

runs, base, kind = sys.argv[1:4]
assert kind in ('min', 'max')
tag = '%s_%s' % (base, kind); bd, od = os.path.join(runs, base), os.path.join(runs, tag)
M = json.load(open(os.path.join(bd, base + '_mesh.json'))); part = M['part']
assert part in WASHER_PLANE, 'S5 covers the Cantilever and L-bracket only (D17)'
G = PARTS[part]; ax = G['axis']; o = [i for i in range(3) if i != ax]; z0, z1 = G['span']
txt = open(os.path.join(bd, base + '.inp')).read()
i0 = txt.index('*Node\n') + 6; i1 = txt.index('*Element, type=C3D10\n'); i2 = i1 + len('*Element, type=C3D10\n'); i3 = txt.index('*Nset, nset=ALLN', i2)
X = np.fromstring(txt[i0:i1].replace('\n', ','), sep=',').reshape(-1, 4); assert (X[:, 0] == np.arange(1, len(X) + 1)).all(); X = X[:, 1:]
C = np.fromstring(txt[i2:i3].replace('\n', ','), sep=',', dtype=np.int64).reshape(-1, 11)[:, 1:] - 1
assert len(X) == M['n_nodes'] and len(C) == M['n_elem']

# boundary faces as lw_mesh: element, face id, 6 nodes, area, normal
F = np.stack([np.sort(C[:, list(f)], 1) for f in A5.CFACES], 1).reshape(-1, 3)
key = (F[:, 0] * len(X) + F[:, 1]) * len(X) + F[:, 2]
_, inv, cnt = np.unique(key, return_inverse=True, return_counts=True)
be, bf = np.nonzero((cnt[inv.ravel()] == 1).reshape(-1, 4))
n6 = C[be[:, None], np.array([A5.face6(f) for f in A5.CFACES])[bf]]
P = X[n6[:, :3]]; nv = np.cross(P[:, 1] - P[:, 0], P[:, 2] - P[:, 0]); L = np.linalg.norm(nv, axis=1); area = 0.5 * L; nax = np.abs(nv[:, ax]) / (L + 1e-30)


def subspace(txt, M):
    """'min' only: Abaqus's Lanczos refuses distributing couplings in *BUCKLE, so use subspace iteration (lowest 10 modes,
    18 vectors, 100 iterations), Buckle first as for every non-contact row. No shift, so D19 does not apply."""
    SEP = '** ----------------------------------------------------------------\n'
    i_st, i_bk = txt.index(SEP + '*Step, name=Static'), txt.index(SEP + '*Step, name=Buckle')
    if i_bk > i_st:
        txt = txt[:i_st] + txt[i_bk:] + txt[i_st:i_bk]
    txt, n = re.subn(r'\*Buckle, eigensolver=lanczos\n[^\n]*\n', '*Buckle, eigensolver=subspace\n10, , 18, 100\n', txt)
    assert n == 1
    M.update(diagnostic_interval='subspace (distributing coupling)', buckle_first=True, lambda_offset=0.0)
    return txt


def nset(name):
    m = re.search(r'\*Nset, nset=%s, instance=%s\n((?:[ \d,]+\n)+)' % (name, A5.INST), txt)
    return np.array(m.group(1).replace('\n', ',').replace(' ', '').strip(',').replace(',,', ',').split(','), np.int64) - 1


add, coup, rep = [], [], []
for k, cc in enumerate(G['holes'], 1):
    wall = np.zeros(len(X), bool); wall[nset('HOLE_%d' % k)] = True
    fw = wall[n6].all(1) & (nax < 0.7)
    a_w, a_ref = float(area[fw].sum()), M['holes'][k - 1]['wall_area']
    assert abs(a_w / a_ref - 1) < 0.01, 'hole %d wall area %.2f vs %.2f' % (k, a_w, a_ref)
    r = dict(hole=k, wall_area=a_w, wall_area_base=a_ref)
    if kind == 'min':
        name = 'BOLT_min_%d' % k
        for fi in range(4):
            m = fw & (bf == fi)
            if m.any():
                add.append('*Elset, elset=_%s_S%d, internal, instance=%s\n' % (name, fi + 1, A5.INST) + A5.lines16(be[m] + 1))
        add.append('*Surface, type=ELEMENT, name=%s\n' % name + ''.join('_%s_S%d, S%d\n' % (name, fi + 1, fi + 1) for fi in range(4) if (fw & (bf == fi)).any()))
        body = '*Distributing, weighting method=LINEAR\n'
    else:
        zw = WASHER_PLANE[part]
        rho = np.hypot(X[:, o[0]] - cc[0], X[:, o[1]] - cc[1])
        fp = (np.abs(X[n6[:, :3], ax] - zw) < PLANE_TOL).all(1) & (nax > 0.9)              # outer face in the washer plane
        on = np.zeros(len(X), bool); on[np.unique(n6[fp])] = True
        ring = on & (rho <= WASHER_R + 1e-3)
        th = np.degrees(np.arctan2(X[ring, o[1]] - cc[1], X[ring, o[0]] - cc[0])) % 360
        gap = float(np.diff(np.sort(np.r_[th, th.min() + 360])).max())
        a_full = float(area[fp & ring[n6].all(1)].sum()); nom = float(np.pi * (WASHER_R ** 2 - M['holes'][k - 1]['r_detected'] ** 2))
        near = fp & (rho[n6[:, :3]].mean(1) <= WASHER_R); a_cen = float(area[near].sum())
        r.update(annulus_nodes=int(ring.sum()), annulus_area_by_centroid=a_cen, annulus_area_fully_coupled=a_full, annulus_area_nominal=nom, max_angle_gap_deg=gap)
        assert gap < 30 and abs(a_cen / nom - 1) < 0.10, 'hole %d: annulus incomplete: %s' % (k, r)
        name = 'BOLT_max_%d_CNS_' % k
        add.append('*Nset, nset=WASH_%d, instance=%s\n' % (k, A5.INST) + A5.lines16(np.where(ring)[0] + 1))
        add.append('*Nset, nset=BOLTN_%d, instance=%s\n' % (k, A5.INST) + A5.lines16(np.where(ring | wall)[0] + 1))
        add.append('*Surface, type=NODE, name=%s, internal\nBOLTN_%d, 1.\n' % (name, k))
        body = '*Kinematic\n'
    old = ('*Surface, type=NODE, name=BOLT_%d_CNS_, internal\nHOLE_%d, 1.\n** Constraint: Bolt%d\n'
           '*Coupling, constraint name=Bolt%d, ref node=RP_HOLE%d, surface=BOLT_%d_CNS_\n*Kinematic\n' % ((k,) * 6))
    assert txt.count(old) == 1, 'base coupling of hole %d not found' % k
    txt = txt.replace(old, '')
    coup.append('** Constraint: Bolt%d\n*Coupling, constraint name=Bolt%d, ref node=RP_HOLE%d, surface=%s\n' % (k, k, k, name) + body)
    rep.append(r)
txt = txt.replace('*End Assembly\n', ''.join(add + coup) + '*End Assembly\n', 1)
txt = txt.replace('*Heading\n', '*Heading\n** S5 support bound "%s" (chapter4 build.py add_supports), from %s\n' % (kind, base), 1)
assert txt.count('*Coupling,') == len(G['holes'])
os.makedirs(od, exist_ok=True)
if kind == 'min':
    txt = subspace(txt, M)
open(os.path.join(od, tag + '.inp'), 'w').write(txt)
M.update(s5_bound=kind, s5_base=base, s5_holes=rep)
json.dump(M, open(os.path.join(od, tag + '_mesh.json'), 'w'), indent=1, default=float)
lw = os.path.join(od, tag + '_lw.npz')
if not os.path.lexists(lw):
    os.symlink(os.path.join(bd, base + '_lw.npz'), lw)
open(os.path.join(od, 'MESH_OK'), 'w').close()
print(tag, json.dumps({k: round(v, 2) for k, v in rep[0].items()}))
