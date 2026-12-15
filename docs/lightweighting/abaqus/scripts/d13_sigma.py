"""d13_sigma.py <run_dir> <tag> --part P -- D13 (Owen, 15 Dec): sigma-bar with sphere diameter D = 1.0 mm and an
excluded band of 1.0 mm around the preserved regions, for every benchmark (python only, no licence).
Same measure as a5_post's sigma* (vendored chapter4 v2 stress_measure.py: max over centres outside the preserve + band
of the sphere-averaged von Mises of the FE field), with diam_mult = band_mult = 1.0 / h_TO (h_TO 0.84 Cantilever/MBB,
0.71 L-bracket), from the kept <tag>_field.npz. Writes <tag>_sigma_D1.json."""
import argparse, json, os, subprocess, sys
HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'vendor_ch4', 'a5'))
from a5_common import PARTS
SM = os.path.join(HERE, 'vendor_ch4', 'stress', 'scripts', 'stress_measure.py')
SM_PY = '/user/work/ub19899/Chapter_4/env/bin/python'
D_MM = 1.0
ap = argparse.ArgumentParser(); ap.add_argument('dir'); ap.add_argument('tag'); ap.add_argument('--part', required=True)
a = ap.parse_args()
G = PARTS[a.part]; m = D_MM / G['h_TO']
J = lambda s: os.path.join(a.dir, a.tag + s)
raw = J('_sigma_D1_raw.json')
if os.path.exists(raw):
    os.remove(raw)
# the CLI writes --out, then its final print expects the D = h_TO key and fails when D != h_TO: judge by the file
subprocess.call([SM_PY, '-u', SM, J('_field.npz'), '--part', G['reg'], '--diam-mult', '%.8f' % m, '--band-mult', '%.8f' % m,
                 '--no-v1', '--no-centroid-rule', '--out', raw])
assert os.path.exists(raw), 'stress_measure wrote no output'
S = json.load(open(raw))
k = [x for x in S if x.startswith('sphere_D') and isinstance(S[x], dict)][0]
out = dict(tag=a.tag, D_mm=D_MM, band_mm=S.get('band_mm'), h_TO=G['h_TO'], key=k, sigma_bar_MPa=S[k]['value'],
           centre=S[k].get('centre'), margin_mm=S[k].get('margin_to_exclusion_mm'))
json.dump(out, open(J('_sigma_D1.json'), 'w'), indent=1, default=float)
print('D13', json.dumps(out, default=float))
