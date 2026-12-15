"""redeck.py <run_dir> <job> -- bring an existing lw_mesh deck to the current step rules (idempotent; mesh, sets and
condition text unchanged; the first rewritten deck is kept as <job>.inp.orig):
  D9  Cantilever / L-bracket: Buckle step FIRST, from the unloaded base state (lambda = eigenvalue); MBB keeps
      Static -> Buckle (closed floor contact in the buckle step; lambda = 1 + mu).
  D10 Lanczos lower bound lambda >= 1 (buckle-first: min eigenvalue 1; MBB: min mu 0), so near-zero spurious modes
      (8 found on the cshell-default L-bracket) cannot break the Sturm count. A mode below 1 fails the requirement tenfold.
Records buckle_first, lambda_offset and lanczos_min_lambda in <job>_mesh.json."""
import json, os, re, sys
d, job = sys.argv[1], sys.argv[2]
p = os.path.join(d, job + '.inp'); J = os.path.join(d, job + '_mesh.json')
M = json.load(open(J)); mbb = M['part'] == 'mbb'
txt = open(p).read(); orig = txt
SEP = '** ----------------------------------------------------------------\n'
i_st = txt.index(SEP + '*Step, name=Static'); i_bk = txt.index(SEP + '*Step, name=Buckle')
if not mbb and i_bk > i_st:                                     # D9
    txt = txt[:i_st] + txt[i_bk:] + txt[i_st:i_bk]
lo = '0.' if mbb else '1.'                                       # D10 (mu >= 0 for MBB, lambda >= 1 otherwise)
if M.get('diagnostic_interval'):                                # diagnostic decks keep their own eigenvalue interval
    print(job, 'diagnostic deck: interval kept'); sys.exit(0)
txt, n = re.subn(r'(\*Buckle, eigensolver=lanczos\n)(\d+), [-0-9.]*, , , \n', r'\g<1>\2, %s, , , \n' % lo, txt)
assert n == 1, 'Buckle data line not found'
if txt != orig:
    if not os.path.exists(p + '.orig') and not os.path.exists(p + '.static_first'):
        os.replace(p, p + '.orig')
    open(p, 'w').write(txt)
M.update(buckle_first=not mbb, lambda_offset=1.0 if mbb else 0.0, lanczos_min_lambda=1.0)
json.dump(M, open(J, 'w'), indent=1, default=float)
print(job, 'deck: %s, Lanczos lower bound %s (lambda >= 1)%s' % ('Static -> Buckle' if mbb else 'Buckle first', lo,
      '' if txt != orig else ' [unchanged]'))
