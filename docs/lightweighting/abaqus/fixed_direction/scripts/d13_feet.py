"""d13_feet.py <run_dir> <tag> --part P -- d13_sigma.py, then for the MBB sigma-bar again with the two central feet (preserve regions of R02, 0.8 mm
thick) excluded as well (R1d, 2026-12-15). <tag>_sigma_D1.json: sigma_bar_MPa = feet excluded, sigma_bar_feet_included_MPa = as before."""
import json, os, subprocess, sys
H = os.path.dirname(os.path.abspath(__file__)); d, tag = sys.argv[1:3]; part = sys.argv[sys.argv.index('--part') + 1]
subprocess.check_call([sys.executable, '-u', os.path.join(H, 'd13_sigma.py')] + sys.argv[1:])
if part == 'mbb':
    f = os.path.join(d, tag + '_sigma_D1.json'); raw = os.path.join(d, tag + '_sigma_D1_feet_raw.json'); J = json.load(open(f)); m = '%.8f' % (1.0 / J['h_TO'])
    if os.path.exists(raw): os.remove(raw)
    # as in d13_sigma.py: the CLI writes --out before its last print fails for D != h_TO, so the file decides
    subprocess.call(['/user/work/ub19899/Chapter_4/env/bin/python', '-u', os.path.join(H, 'vendor_ch4/stress/scripts/stress_measure.py'), os.path.join(d, tag + '_field.npz'), '--part', 'mbb',
                     '--reg', os.path.join(H, 'reg_mbb_feet0p8.json'), '--diam-mult', m, '--band-mult', m, '--no-v1', '--no-centroid-rule', '--out', raw])
    S = json.load(open(raw)); s = S[[k for k in S if k.startswith('sphere_D') and isinstance(S[k], dict)][0]]
    J.update(sigma_bar_feet_included_MPa=J['sigma_bar_MPa'], centre_feet_included=J['centre'], sigma_bar_MPa=s['value'], centre=s.get('centre'), feet_excluded_mm=0.8)
    json.dump(J, open(f, 'w'), indent=1, default=float); print('D13 feet', json.dumps(J, default=float))
