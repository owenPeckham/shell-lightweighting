"""collect.py -- results.csv (one row per design x BC x mesh) from runs/<tag>/ (python only).

  python collect.py [--runs $WORK/shell-lightweighting/abaqus/runs] [--out ../results.csv]

Tags: <design>_<part>_s<scale>[_<bc>], design = solid | solidstl | <tool>-<run> (e.g. cshell-default); bc default req.
Ratios: c/c0 and lambda1/lambda1_0 against the same-pipeline solid of the same part, BC and scale: 'solidstl' (the
bundle's tessellation of the STEP = the tools' solid, D8), else 'solid' (gmsh tessellation of the STEP); thesis values (brief §1); the tools' own
ratios (runs_summary.csv: c_ratio_check, lam1_ratio_check, i.e. c/c* and lambda1/lambda* with c*, lambda* the tool's solid).
Requirement met: c/c0 <= 1 and lambda1/lambda1_0 >= 1.  Mesh change: finest vs next scale of the same design.
"""
import argparse, csv, glob, json, os, re
import numpy as np

HERE = os.path.dirname(os.path.abspath(__file__))
THESIS = {'cantilever': (159.76, 3.19), 'lbracket': (844.57, 10.32), 'mbb': (63.05, 12.12)}
LSTAR_D25 = {'mbb': 12.63}
PARTNAME = {'cantilever': 'Cantilever', 'lbracket': 'L-bracket', 'mbb': 'MBB'}


def tool_ratios():
    f = os.path.join(HERE, '..', '..', 'runs_summary.csv')
    out = {}
    if os.path.exists(f):
        for r in csv.DictReader(open(f)):
            out[(r['tool'], r['run'], r['part'])] = r
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--runs', default='/user/work/ub19899/shell-lightweighting/abaqus/runs')
    ap.add_argument('--out', default=os.path.join(HERE, '..', 'results.csv'))
    a = ap.parse_args()
    TR = tool_ratios()
    rows = []
    for d in sorted(glob.glob(os.path.join(a.runs, '*'))):
        tag = os.path.basename(d)
        m = re.match(r'(.+?)_(cantilever|lbracket|mbb)_s(\d+)(?:_(\w+))?$', tag)
        if not m:
            continue
        design, part, sc, bc = m.group(1), m.group(2), m.group(3), m.group(4) or 'req'
        r = dict(tag=tag, design=design, part=part, scale=float(sc) / (1 if sc == '1' else 1000), bc=bc)
        mj = os.path.join(d, tag + '_mesh.json')
        if os.path.exists(mj):
            M = json.load(open(mj))
            r.update(n_elem=M.get('n_elem'), n_nodes=M.get('n_nodes'), S0_pass=M['S0'].get('pass'),
                     S0_volume_rel_err=M['S0'].get('volume_rel_err'), n_shells=M['S0'].get('n_shells'),
                     S1_pass=M.get('S1_pass'), mesh_volume_rel_err=M.get('linear', {}).get('volume_rel_err'),
                     min_dihedral_deg=M.get('linear', {}).get('min_dihedral_deg'), pad_area=M.get('pad_area'),
                     hole_wall_area=sum(h['wall_area'] for h in M.get('holes', [])), feet_area=M.get('feet_area'))
        aj = os.path.join(d, tag + '_a5.json')
        if os.path.exists(aj):
            A = json.load(open(aj))
            r.update(c_Nmm=A['c_Nmm'], lambda1=A['lambda1'], mass_g=A['mass_g'], volume_mm3=A['volume_mm3'],
                     sigma_bar_MPa=A.get('sigma_star_MPa'), s_raw_MPa=A.get('s_raw_MPa'),
                     RF_z_N=A.get('RF_support_sum_z_N'), mode1_type_L5=A.get('mode1_type'),
                     eigs=json.dumps([round(A['eig%d' % i], 4) for i in range(1, 11) if 'eig%d' % i in A]))
            if r.get('sigma_bar_MPa'):          # D = h_TO (0.84 / 0.71 mm): secondary since D13
                r['lambda_Y'] = 36.6 / r['sigma_bar_MPa']; r['lambda_S'] = 48.3 / r['sigma_bar_MPa']
                r['P_cap_Y_hTO_kN'] = 0.2 * min(r['lambda1'], r['lambda_Y']); r['P_cap_S_hTO_kN'] = 0.2 * min(r['lambda1'], r['lambda_S'])
        sj = os.path.join(d, tag + '_sigma_D1.json')   # D13 (Owen, 15 Dec): D = 1.0 mm, band 1.0 mm: primary
        if os.path.exists(sj):
            S1 = json.load(open(sj))
            r['sigma_bar_D1_MPa'] = S1['sigma_bar_MPa']; r['lambda_Y_D1'] = 36.6 / S1['sigma_bar_MPa']
            r['lambda_S_D1'] = 48.3 / S1['sigma_bar_MPa']
            if 'lambda1' in r:
                r['P_cap_Y_D1_kN'] = 0.2 * min(r['lambda1'], r['lambda_Y_D1'])
                r['P_cap_S_D1_kN'] = 0.2 * min(r['lambda1'], r['lambda_S_D1'])
                r['P_cap_D1_governing'] = 'buckling (lambda1)' if r['lambda1'] <= r['lambda_S_D1'] else 'strength (lambda_S)'
        lj = os.path.join(d, tag + '_lw.json')
        if os.path.exists(lj):
            Lw = json.load(open(lj))
            m1 = next((x for x in Lw['modes'] if x['lambda'] > 0), {})
            r.update(mode1_tag=Lw.get('mode1_tag'), mode1_bc=Lw.get('mode1_bc'), mode1_E_v=m1.get('E_v'), mode1_V_v=m1.get('V_v'),
                     modes_tags=json.dumps([x['tag'][0] + ('b' if x['bc'] else '') for x in Lw['modes']]))
        ct, lt = THESIS[part]
        if part == 'mbb' and bc == 'bil':     # D15: bilateral feet judged against chapter4 D25 lambda* 12.63, c* 63.05
            lt = LSTAR_D25['mbb']
        if 'c_Nmm' in r:
            r['c_vs_thesis'] = r['c_Nmm'] / ct - 1; r['lambda1_vs_thesis'] = r['lambda1'] / lt - 1
            if part in LSTAR_D25:
                r['lambda1_vs_D25'] = r['lambda1'] / LSTAR_D25[part] - 1
        r['done'] = os.path.exists(os.path.join(d, 'POST_OK'))
        rows.append(r)
    idx = {(r['design'], r['part'], r['scale'], r['bc']): r for r in rows}
    for r in rows:
        # reference solid (D8): the tools' solid STL ('solidstl', bundle) if meshed, else the STEP route ('solid')
        s = idx.get(('solidstl', r['part'], r['scale'], r['bc']))
        if not (s and 'c_Nmm' in s):
            s = idx.get(('solid', r['part'], r['scale'], r['bc']))
        r['ref_solid'] = s['design'] if s else None
        if s and 'c_Nmm' in r and 'c_Nmm' in s:
            r['c_ratio'] = r['c_Nmm'] / s['c_Nmm']; r['lambda1_ratio'] = r['lambda1'] / s['lambda1']
            r['mass_ratio'] = r['mass_g'] / s['mass_g']
            r['meets'] = bool(r['c_ratio'] <= 1 and r['lambda1_ratio'] >= 1)
        if r['design'] not in ('solid', 'solidstl') and '-' in r['design']:
            tool, run = r['design'].split('-', 1)
            t = TR.get((tool, run, PARTNAME[r['part']]))
            if t:
                r['tool_c_ratio'] = float(t['c_ratio_check'] or 'nan'); r['tool_lambda1_ratio'] = float(t['lam1_ratio_check'] or 'nan')
                r['tool_mass_saving'] = float(t['mass_saving'] or 'nan')
        # mesh change against the next-coarser scale of the same design/BC
        sc = sorted({k[2] for k in idx if k[0] == r['design'] and k[1] == r['part'] and k[3] == r['bc']}, reverse=True)
        if r['scale'] in sc and sc.index(r['scale']) > 0 and 'c_Nmm' in r:
            q = idx[(r['design'], r['part'], sc[sc.index(r['scale']) - 1], r['bc'])]
            if 'c_Nmm' in q:
                r['dc_vs_coarser'] = r['c_Nmm'] / q['c_Nmm'] - 1; r['dlambda1_vs_coarser'] = r['lambda1'] / q['lambda1'] - 1
    # D14 (Owen, 15 Dec): primary level = scale 0.667 (size t/3 in walls); converged = c and lambda1 within 2 % of
    # each adjacent level (s1 coarser, s444 finer where it exists)
    for r in rows:
        r['primary'] = abs(r['scale'] - 0.667) < 1e-6
    for r in rows:
        if not r['primary'] or 'c_Nmm' not in r:
            continue
        ch = []
        if r.get('dc_vs_coarser') is not None:
            ch.append((r['dc_vs_coarser'], r['dlambda1_vs_coarser']))
        fin = idx.get((r['design'], r['part'], 0.444, r['bc']))
        if fin and 'c_Nmm' in fin:
            ch.append((fin['c_Nmm'] / r['c_Nmm'] - 1, fin['lambda1'] / r['lambda1'] - 1))
            r['dc_vs_finer'] = ch[-1][0]; r['dlambda1_vs_finer'] = ch[-1][1]
        if ch:
            r['converged_2pct'] = all(abs(a_) <= 0.02 and abs(b_) <= 0.02 for a_, b_ in ch)
    keys = []
    for r in rows:
        keys += [k for k in r if k not in keys]
    with open(a.out, 'w', newline='') as f:
        w = csv.DictWriter(f, keys); w.writeheader(); [w.writerow(r) for r in rows]
    for r in rows:
        print('%-34s c %-9s l1 %-8s m %-7s  c/c0 %-7s l/l0 %-7s vs thesis c %-7s l %-7s  dc %-7s dl %s' % tuple(
            [r['tag']] + [('%.4g' % r[k]) if isinstance(r.get(k), float) else str(r.get(k, '-'))
                          for k in ('c_Nmm', 'lambda1', 'mass_g', 'c_ratio', 'lambda1_ratio', 'c_vs_thesis',
                                    'lambda1_vs_thesis', 'dc_vs_coarser', 'dlambda1_vs_coarser')]))


if __name__ == '__main__':
    main()
