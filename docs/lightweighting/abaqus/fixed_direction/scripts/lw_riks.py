"""lw_riks.py <runs_dir> <base_tag> --table {A,B,C} [--imp 0.05] -- S6 Riks deck from a finished linear row (no licence).

Recipe of chapter4 models/build.py ('riks' variants) and fix_imp.py, on this study's mesh and condition text:
  material PA11_MJF_XY + *Plastic table A/B/C (build.py PLASTIC); *IMPERFECTION from the lowest positive buckling mode
  of the linear row (its .fil, Buckle step: 1 for buckle-first decks, 2 for MBB), scale --imp mm (0.05);
  *Static, riks, NLGEOM: initial arc 0.02, total 1.0, min 1e-9, max 0.25, max LPF 100, 400 increments;
  load = the linear row's pad pressure (P0 at LPF 1); history LPF (automatic) and U3 of the pad nodes; field U, S,
  PEEQ, EVOL every 5 increments.  Condition text (couplings, encastre RPs, MBB frictionless floor contact) unchanged.
Writes <runs_dir>/<base>_riks<T>/<base>_riks<T>.inp, links <base>.fil, copies the mesh json/lw npz, writes MESH_OK.
"""
import argparse, json, os, re
import numpy as np

PLASTIC = {   # chapter4 models/build.py
    'A': ((37.8, 0.0), (39.2, 0.0050), (39.9, 0.0086), (40.9, 0.0150), (42.4, 0.0259), (45.0, 0.0448), (50.3, 0.0774), (58.2, 0.1339)),
    'B': ((43.6, 0.0), (44.9, 0.0050), (45.4, 0.0089), (46.1, 0.0159), (47.6, 0.0284), (50.9, 0.0508), (58.0, 0.0906), (68.5, 0.1617)),
    'C': ((33.1, 0.0), (34.5, 0.0050), (35.3, 0.0091), (36.5, 0.0164), (38.5, 0.0297), (42.4, 0.0538), (49.8, 0.0975), (58.7, 0.1766)),
}
SEP = '** ----------------------------------------------------------------\n'


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('runs'); ap.add_argument('base'); ap.add_argument('--table', required=True, choices='ABC')
    ap.add_argument('--imp', type=float, default=0.05)
    a = ap.parse_args()
    bd = os.path.join(a.runs, a.base); tag = '%s_riks%s' % (a.base, a.table); od = os.path.join(a.runs, tag)
    assert os.path.exists(os.path.join(bd, 'ABQ_OK')), 'linear row not solved: %s' % a.base
    txt = open(os.path.join(bd, a.base + '.inp')).read()
    M = json.load(open(os.path.join(bd, a.base + '_mesh.json')))
    steps = re.findall(r'\*Step, name=(\w+)', txt)
    bstep = steps.index('Buckle') + 1
    # lowest positive buckling mode (fix_imp.py); lambda = offset + eigenvalue
    # D19: modes only from a valid shift (|initial shift| >= 0.1): the <base>_bk1 rerun when there is one, else the base
    src, off = a.base, M.get('lambda_offset', 1.0)
    if os.path.exists(os.path.join(a.runs, a.base + '_bk1', 'ABQ_OK')):
        src, off, bstep = a.base + '_bk1', 0.0, 1
    sd = os.path.join(a.runs, src)
    sh = re.search(r'INITIAL SHIFT VALUE\s+(\S+)', open(os.path.join(sd, src + '.msg'), errors='replace').read())
    assert sh is None or abs(float(sh.group(1))) >= 0.1, 'D19: modes of %s come from a near-zero shift (%s)' % (src, sh.group(1))
    R = np.load(os.path.join(sd, src + '_res.npz'), allow_pickle=True)
    lam = np.asarray(R['bk_eig'], float) + off
    # D20 (Owen, 16 Dec): the imperfection is the mode that defines lambda1, the lowest with E_bc <= 0.5 (not a hole-rim mode)
    md = [x for x in json.load(open(os.path.join(sd, src + '_lw.json')))['modes'] if x['lambda'] > 0 and x['E_bc'] <= 0.5]
    assert md, 'D20: every computed mode of %s is a bolt-hole rim mode' % src
    mode = int(min(md, key=lambda x: x['lambda'])['abaqus_mode'])
    model = txt[:txt.index(SEP + '*Step')]
    el = re.search(r'\*Elastic\n[^\n]*\n', model)
    model = model[:el.end()] + '*Plastic\n' + ''.join('%g, %g\n' % r for r in PLASTIC[a.table]) + model[el.end():]
    assert '*Dsload' not in txt, 'linear deck still has a pressure load'          # D21: fixed direction
    load = re.search(r'\*\* FIXED-DIRECTION PAD LOAD \(consistent nodal forces of ([-0-9.eE+]+)\)\n\*Cload(?:, op=NEW)?\n((?:[^*][^\n]*\n)+)', txt)
    p = float(load.group(1))
    deck = (model.replace('*Heading\n', '*Heading\n** lw_riks: %s, table %s, imperfection mode %d x %g mm\n' % (a.base, a.table, mode, a.imp), 1)
            + '*IMPERFECTION, FILE=%s, STEP=%d\n%d, %g\n' % (src, bstep, mode, a.imp)
            + SEP + '*Step, name=Riks, nlgeom=YES, inc=400\n*Static, riks\n0.02, 1., 1e-09, 0.25, 100.,\n'
            + '** FIXED-DIRECTION PAD LOAD (consistent nodal forces of %g)\n*Cload\n' % p + load.group(2)
            + '*Restart, write, frequency=0\n*Output, field, frequency=5\n*Node Output\nU, RF\n'
            + '*Element Output, directions=YES\nS, PEEQ, EVOL\n'
            + '*Output, history, frequency=1\n*Node Output, nset=PAD_N\nU3\n*Energy Output\nALLWK, ALLSE, ALLPD\n*End Step\n')
    os.makedirs(od, exist_ok=True)
    open(os.path.join(od, tag + '.inp'), 'w').write(deck)
    fil = os.path.join(od, src + '.fil')
    if not os.path.exists(fil):
        os.symlink(os.path.join(sd, src + '.fil'), fil)
    M2 = dict(M); M2.update(riks=dict(base=a.base, mode_source=src, table=a.table, imp_mm=a.imp, mode=mode, lambda_mode=float(lam[mode - 1]),
                                      buckle_step=bstep, pressure=p))
    json.dump(M2, open(os.path.join(od, tag + '_mesh.json'), 'w'), indent=1, default=float)
    lw = os.path.join(bd, a.base + '_lw.npz')
    if os.path.exists(lw) and not os.path.exists(os.path.join(od, tag + '_lw.npz')):
        os.symlink(lw, os.path.join(od, tag + '_lw.npz'))
    open(os.path.join(od, 'MESH_OK'), 'w').close()
    print(tag, 'mode', mode, 'lambda %.4f' % lam[mode - 1], 'buckle step', bstep, 'p %.5g' % p)


if __name__ == '__main__':
    main()
