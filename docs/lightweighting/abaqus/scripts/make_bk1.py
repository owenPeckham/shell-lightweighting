"""make_bk1.py <runs_dir> <base_tag> -- D19 (Owen, 15 Dec evening): Buckle-only rerun of a finished Cantilever / L-bracket
linear row on the same mesh, Lanczos minimum eigenvalue 1 (initial shift 0.99). Why: from a near-zero automatic shift
lambda1 loses digits as the mesh gets finer (chapter4 study/prerun, prerun/investigations/W6_HANDOVER.md).
Model data and the Buckle step are the base deck's; only the data line changes and the Static step is dropped (c and
sigma-bar stay those of the base row). Writes <base>_bk1/ (the base row's outputs are not touched)."""
import json, os, re, sys
runs, base = sys.argv[1], sys.argv[2]
NMODES = sys.argv[3] if len(sys.argv) > 3 else None          # D20: more modes where hole-rim modes fill the list
SEP = '** ----------------------------------------------------------------\n'
tag = base + '_bk1'; bd, od = os.path.join(runs, base), os.path.join(runs, tag)
M = json.load(open(os.path.join(bd, base + '_mesh.json')))
assert M['part'] in ('cantilever', 'lbracket'), 'D19 is for Cantilever and L-bracket rows only'
txt = open(os.path.join(bd, base + '.inp')).read()
i_bk, i_st = txt.index(SEP + '*Step, name=Buckle'), txt.index(SEP + '*Step, name=Static')
model = txt[:min(i_bk, i_st)]
bk = txt[i_bk:i_st] if i_bk < i_st else txt[i_bk:]
bk, n = re.subn(r'(\*Buckle, eigensolver=lanczos\n)(\d+), [-0-9.]*, , , \n', (r'\g<1>%s, 1., , , \n' % NMODES) if NMODES else r'\g<1>\2, 1., , , \n', bk)
assert n == 1 and bk.count('*End Step') == 1 and '*NODE FILE\nU\n' in bk
os.makedirs(od, exist_ok=True)
open(os.path.join(od, tag + '.inp'), 'w').write(model + bk)
M.update(buckle_only=True, bk1_base=base, buckle_first=True, lambda_offset=0.0, lanczos_min_lambda=1.0)
json.dump(M, open(os.path.join(od, tag + '_mesh.json'), 'w'), indent=1, default=float)
lw = os.path.join(od, tag + '_lw.npz')
if not os.path.lexists(lw):
    os.symlink(os.path.join(bd, base + '_lw.npz'), lw)
open(os.path.join(od, 'MESH_OK'), 'w').close()
print(tag, 'Buckle-only deck written (minimum eigenvalue 1)')
