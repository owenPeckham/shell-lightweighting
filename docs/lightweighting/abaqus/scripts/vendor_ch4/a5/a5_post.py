"""a5_post.py -- results row of one A5 evaluation (python only, no licence).

  python a5_post.py <dir> <job> --part P [--tag T] [--source S] [--export-json step_export.json] [--csv OUT.csv]
                    [--no-stress] [--no-thk]

Reads <dir>/<job>_res.npz (vendor/extract_v2.py), <job>_field.npz (vendor/export_field.py), <job>_mesh.json.
Outputs (units N, mm, MPa, g):
  c = 2 ALLWK (= P0 d); c/c*;   mass = rho * sum(EVOL)
  lambda_i = 1 + mu_i (Buckle is a perturbation step from the P0 base state); lambda1 = lowest positive;
  first 10 with the v1 global/local classification (post.buckle_metrics: L5 > 0.5 -> local)
  sigma* = v2 stress_measure.py sphere D = h_TO, evaluation domain = outside preserve + h_TO band (D9);
  raw peak (max IP von Mises) and its element centroid; v1 d = 2 mm corrected peak for reference
  thinnest wall: v1 inward ray casting on the final mesh (corner tets); size check h_face <= t/3 on the boundary
Writes <dir>/<job>_a5.json and appends one row to --csv.
"""
import argparse, csv, json, os, subprocess, sys
import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, os.path.join(HERE, 'vendor')); sys.path.insert(0, HERE)
import post                                    # vendor copy of models/post.py
from a5_common import PARTS, RHO, P0, thickness, wpct

SM = os.path.join(HERE, '..', 'stress', 'scripts', 'stress_measure.py')   # lw study: vendored copy (was ~/Chapter_4/v2/stress/scripts)
SM_PY = '/user/work/ub19899/Chapter_4/env/bin/python'

ap = argparse.ArgumentParser()
ap.add_argument('dir'); ap.add_argument('job'); ap.add_argument('--part', required=True)
ap.add_argument('--tag', default=None); ap.add_argument('--source', default='')
ap.add_argument('--export-json', default=None); ap.add_argument('--csv', default=None)
ap.add_argument('--lambda-offset', type=float, default=1.0, help='lambda = offset + eigenvalue: 1 (default, Buckle after the P0 '
                'Static step) or 0 (a5_mesh.py --buckle-first: Buckle from the unloaded state)')
ap.add_argument('--no-stress', action='store_true'); ap.add_argument('--no-thk', action='store_true')
a = ap.parse_args()
G = PARTS[a.part]
J = lambda s: os.path.join(a.dir, a.job + s)
R = post.load(J('_res.npz'))
mesh = json.load(open(J('_mesh.json'))) if os.path.exists(J('_mesh.json')) else {}
row = dict(tag=a.tag or a.job, part=a.part, job=a.job, source=a.source, scale=mesh.get('scale'),
           hglob_mm=mesh.get('hglob'), n_elem=int(len(R['elem_labels'])), n_nodes=int(len(R['node_labels'])))
if a.export_json and os.path.exists(a.export_json):
    ex = json.load(open(a.export_json))
    s1 = ex.get('s1', {}); pr = ex.get('params', {})
    row.update(exp_status=ex.get('status'), exp_method=ex.get('method'), exp_level=1.5, exp_sigma_vox=s1.get('sigma_vox'),
               exp_iso_level=s1.get('iso_level'), exp_tol_vox=pr.get('step_tol_voxels'), exp_route=ex.get('route', ex.get('mesher')),
               exp_R_V=ex.get('metrics', {}).get('R_V'))
# ---- static
W = float(R['st_ALLWK'])
row['ALLWK_Nmm'] = W
row['c_Nmm'] = 2 * W
row['c_ratio'] = row['c_Nmm'] / G['cstar']
row['ALLSE_check'] = 2 * float(R.get('st_ALLSE', np.nan))
row['volume_mm3'] = float(R['evol'].sum())
row['mass_g'] = row['volume_mm3'] * RHO * 1e6
row['pad_area_mm2'] = mesh.get('pad_area')
mis = np.nanmax(R['st_mises_ip'], axis=1)
e_raw = int(np.nanargmax(mis))
lab2i = post._idx(R); conn = lab2i[R['conn']]
cen = R['X'][conn[:, :4]].mean(1)
row['s_raw_MPa'] = float(mis[e_raw]); row['x_s_raw'] = np.round(cen[e_raw], 2).tolist()
if 'st_RF_other' in R and len(R['st_RF_other']):
    row['RF_support_sum_z_N'] = float(np.asarray(R['st_RF_other'])[:, 2].sum())   # RPs (+ floor RP): equilibrium = +P0
# ---- buckling: lambda = 1 + mu
R2 = dict(R); R2['bk_eig'] = np.asarray(R['bk_eig'], float) + a.lambda_offset
row['lambda_offset'] = a.lambda_offset
bk = post.buckle_metrics(R2)
row['lambda1'] = bk['lambda1']; row['lambda_ratio'] = bk['lambda1'] / G['lstar']
row['n_eig'] = len(bk['eig']); row['n_negative_lambda'] = len(bk['negative'])
modes = sorted(bk['modes'], key=lambda m: m['lambda'])
for i, md in enumerate(modes[:10]):
    row['eig%d' % (i + 1)] = md['lambda']; row['eig%d_type' % (i + 1)] = md['type']; row['eig%d_L5' % (i + 1)] = md['L5']
row['mode1_type'] = next((m['type'] for m in modes if m['lambda'] > 0), None)
# ---- thinnest wall (v1 ray casting) and the size rule
if not a.no_thk:
    c4, area, t, F = thickness(R['X'], conn)
    ok = np.isfinite(t)
    row['thk_min_mm'] = float(t[ok].min())
    for q in (0.5, 1, 2):
        row['thk_p%g_mm' % q] = wpct(t[ok], area[ok], q)
    Xf = R['X'][F]
    he = np.max(np.stack([np.linalg.norm(Xf[:, i] - Xf[:, (i + 1) % 3], axis=1) for i in range(3)], 1), 1)
    viol = ok & (he > t / 3.0)
    row['size_rule_viol_area_frac'] = float(area[viol].sum() / area.sum())
    row['h_face_max_over_t_p99'] = wpct((he / t)[ok], area[ok], 99)
    np.savez_compressed(J('_thk.npz'), cen=c4, area=area, t=t, he=he)
# ---- sigma*
if not a.no_stress:
    out = J('_sigma.json')
    subprocess.check_call([SM_PY, '-u', SM, J('_field.npz'), '--part', G['reg'], '--diam-mult', '1', '--out', out])
    S = json.load(open(out))
    sd = S['sphere_D1h']
    row['sigma_star_MPa'] = sd['value']; row['x_sigma_star'] = np.round(sd['centre'], 2).tolist()
    row['sigma_star_margin_mm'] = sd.get('margin_to_exclusion_mm')
    row['s_raw_sm_MPa'] = S['raw']['value']; row['s_raw_in_eval_domain'] = S['raw']['in_eval_domain']
    row['s_cor_d2_MPa'] = S.get('corrected_d2', {}).get('value') if isinstance(S.get('corrected_d2'), dict) else S.get('corrected_d2')
json.dump(row, open(J('_a5.json'), 'w'), indent=1, default=float)
print(json.dumps({k: row[k] for k in row if not k.startswith('eig')}, default=float))
if a.csv:
    new = not os.path.exists(a.csv)
    keys = list(row.keys())
    if not new:
        with open(a.csv) as f:
            old = next(csv.reader(f))
        keys = old + [k for k in keys if k not in old]
        if keys != old:   # rewrite with the widened header
            rows = list(csv.DictReader(open(a.csv)))
            with open(a.csv, 'w', newline='') as f:
                w = csv.DictWriter(f, fieldnames=keys); w.writeheader(); [w.writerow(r) for r in rows]
    with open(a.csv, 'a', newline='') as f:
        w = csv.DictWriter(f, fieldnames=keys, extrasaction='ignore')
        if new:
            w.writeheader()
        w.writerow({k: (json.dumps(v) if isinstance(v, list) else v) for k, v in row.items()})
