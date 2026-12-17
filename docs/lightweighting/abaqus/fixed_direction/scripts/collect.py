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
THESIS = {'cantilever': (159.954, 3.2849), 'lbracket': (844.895, 10.312), 'mbb': (61.657, 14.027)}     # fixed direction, MBB feet fixed (chapter4 requirements_v2.csv, b5228567)
# S5: chapter4 study/bounds results/summary_v1.csv k_min_lit / k_max_lit as c = P0^2 / k (N mm)
BOUNDS_C = {('cantilever', 'min'): 245.12, ('cantilever', 'max'): 139.28, ('lbracket', 'min'): 1162.7, ('lbracket', 'max'): 767.41}
LSTAR_D25 = {'mbb': 12.63}
PARTNAME = {'cantilever': 'Cantilever', 'lbracket': 'L-bracket', 'mbb': 'MBB'}


def tool_ratios():
    f = os.path.join(HERE, '..', '..', 'runs_summary.csv')
    out = {}
    if os.path.exists(f):
        for r in csv.DictReader(open(f)):
            out[(r['tool'], r['run'], r['part'])] = r
    return out


def part_mode(d, tag):
    """D20: {lambda, E_bc, rim_below} of the lowest positive mode with E_bc <= 0.5; {} if none of the computed modes
    qualifies; None if the mode tags are not there yet"""
    p = os.path.join(d, tag + '_lw.json')
    if not os.path.exists(p):
        return None
    pos = sorted((x for x in json.load(open(p))['modes'] if x['lambda'] > 0), key=lambda x: x['lambda'])
    for i, x in enumerate(pos):
        if x['E_bc'] <= 0.5:
            return {'lambda': x['lambda'], 'E_bc': x['E_bc'], 'rim_below': i}
    return {}


def initial_shift(d, tag):
    """(first 'INITIAL SHIFT VALUE' of <tag>.msg or None, eigensolver of the deck's Buckle step)"""
    sh = None; p = os.path.join(d, tag + '.msg')
    if os.path.exists(p):
        m = re.search(r'INITIAL SHIFT VALUE\s+(\S+)', open(p, errors='replace').read())
        sh = float(m.group(1)) if m else None
    solver = 'lanczos'
    try:
        if json.load(open(os.path.join(d, tag + '_mesh.json'))).get('diagnostic_interval', '').startswith('subspace'):
            solver = 'subspace'
    except (OSError, AttributeError):
        pass
    return sh, solver


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--runs', default='/user/work/ub19899/shell-lightweighting/abaqus_fd/runs')
    ap.add_argument('--out', default=os.path.join(HERE, '..', 'results.csv'))
    a = ap.parse_args()
    TR = tool_ratios()
    rows = []
    for d in sorted(glob.glob(os.path.join(a.runs, '*'))):
        tag = os.path.basename(d)
        m = re.match(r'(.+?)_(cantilever|lbracket|mbb)_s(\d+)(?:_(\w+))?$', tag)
        if not m or tag.endswith('_bk1'):       # _bk1: D19 Buckle-only reruns, merged into their base row below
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
            # D19 (Owen, 15 Dec evening): Lanczos initial shift; |shift| < 0.1 -> lambda1 invalid until the Buckle-only rerun
            sh, solver = initial_shift(d, tag)
            r['initial_shift'] = sh; r['eigensolver'] = solver; r['lambda1_source'] = tag
            r['lambda1_valid'] = solver == 'subspace' or (sh is not None and abs(sh) >= 0.1)
            bt = tag + '_bk1'; bd = os.path.join(a.runs, bt)
            if os.path.exists(os.path.join(bd, 'POST_OK')):
                B1 = json.load(open(os.path.join(bd, bt + '_lw.json'))); sh1, _ = initial_shift(bd, bt)
                r.update(lambda1_low_shift=r['lambda1'], initial_shift_rerun=sh1, lambda1=B1['lambda1'], lambda1_source=bt,
                         lambda1_valid=sh1 is not None and abs(sh1) >= 0.1, eigs=json.dumps([round(x['lambda'], 4) for x in B1['modes'][:10]]))
            # D20 (Owen, 16 Dec): lambda1 = lowest positive mode with at most half its strain energy within 2 mm of the coupled
            # bolt-hole walls (E_bc <= 0.5); the raw lowest mode stays in lambda1_raw
            r['lambda1_raw'] = r['lambda1']; pm = part_mode(os.path.join(a.runs, r['lambda1_source']), r['lambda1_source'])
            if pm:
                r['lambda1'] = pm['lambda']; r['lambda1_E_bc'] = pm['E_bc']; r['n_rim_modes_below'] = pm['rim_below']
            elif pm is not None:
                r['lambda1_valid'] = False; r['lambda1_note'] = 'every computed mode is a bolt-hole rim mode: more modes needed'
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
        if r.get('lambda1_source', tag) != tag:
            lj = os.path.join(a.runs, r['lambda1_source'], r['lambda1_source'] + '_lw.json')
        if os.path.exists(lj):
            Lw = json.load(open(lj))
            m1 = next((x for x in Lw['modes'] if x['lambda'] > 0 and x['E_bc'] <= 0.5), None) or next((x for x in Lw['modes'] if x['lambda'] > 0), {})   # D20
            r.update(mode1_tag=m1.get('tag'), mode1_bc=m1.get('bc'), mode1_E_v=m1.get('E_v'), mode1_V_v=m1.get('V_v'),
                     modes_tags=json.dumps([x['tag'][0] + ('b' if x['bc'] else '') for x in Lw['modes']]))
        ct, lt = THESIS[part]
        if part == 'mbb' and bc == 'bil':     # D15: bilateral feet judged against chapter4 D25 lambda* 12.63, c* 63.05
            lt = LSTAR_D25['mbb']
        if part == 'mbb' and bc != 'fix':
            r['superseded'] = 'superseded, D17'
        if 'c_Nmm' in r and (part, bc) in BOUNDS_C:
            r['c_vs_thesis'] = r['c_Nmm'] / BOUNDS_C[(part, bc)] - 1
        elif 'c_Nmm' in r and bc not in ('min', 'max'):
            r['c_vs_thesis'] = r['c_Nmm'] / ct - 1; r['lambda1_vs_thesis'] = r['lambda1'] / lt - 1
            if part in LSTAR_D25 and bc != 'fix':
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
            r['lambda1_ratio_valid'] = bool(r.get('lambda1_valid') and s.get('lambda1_valid'))
            r['meets'] = bool(r['c_ratio'] <= 1 and r['lambda1_ratio'] >= 1) if r['lambda1_ratio_valid'] else 'pending D19'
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
        q1 = idx.get((r['design'], r['part'], 1.0, r['bc']), {})
        if ch and not (r.get('lambda1_valid') and q1.get('lambda1_valid', True) and (not fin or fin.get('lambda1_valid', True))):
            r['converged_2pct'] = 'pending D19'
        elif ch:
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
