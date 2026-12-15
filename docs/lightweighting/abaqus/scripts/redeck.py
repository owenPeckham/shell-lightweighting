"""redeck.py <run_dir> <job> -- D9: put the Buckle step (from the unloaded base state, min eigenvalue 0, lambda = the
eigenvalue) before the Static step in an existing lw_mesh deck (Cantilever / L-bracket: no contact, so the same lambda as
Static-then-Buckle; chapter4's positive-only 'reqpos' Lanczos after the L-bracket Sturm-count failure). Mesh, sets and
condition text unchanged; the original deck is kept as <job>.inp.static_first. Records buckle_first in <job>_mesh.json."""
import json, os, re, sys
d, job = sys.argv[1], sys.argv[2]
p = os.path.join(d, job + '.inp'); J = os.path.join(d, job + '_mesh.json')
txt = open(p).read()
SEP = '** ----------------------------------------------------------------\n'
i_st = txt.index(SEP + '*Step, name=Static'); i_bk = txt.index(SEP + '*Step, name=Buckle')
if i_bk < i_st:
    print(job, 'already buckle-first'); sys.exit(0)
static, buckle = txt[i_st:i_bk], txt[i_bk:]
buckle2, n = re.subn(r'(\*Buckle, eigensolver=lanczos\n)(\d+), -1\., , , \n', r'\g<1>\2, 0., , , \n', buckle)
assert n == 1, 'Buckle data line not found'
assert '*End Step' in static and buckle2.rstrip().endswith('*End Step')
os.replace(p, p + '.static_first')
open(p, 'w').write(txt[:i_st] + buckle2 + static)
M = json.load(open(J)); M['buckle_first'] = True; M['lambda_offset'] = 0.0; json.dump(M, open(J, 'w'), indent=1, default=float)
print(job, 'buckle-first deck written (min eigenvalue 0, lambda = eigenvalue)')
