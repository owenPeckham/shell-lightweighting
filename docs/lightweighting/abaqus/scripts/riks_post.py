"""riks_post.py <run_dir> <tag> -- S6 limit load of one Riks row (python only, no licence).
parse_sta and riks_limit copied from chapter4 models/final_analysis.py: LPF per converged increment (.sta, plus the
extracted LPF history when present); lambda_nl = first local maximum of LPF, else the first point where the tangent
stiffness dLPF/d(pad U3) falls below 10 % of the initial one, else the last increment (flagged 'no limit point').
Writes <tag>_riks.json (lambda_nl, criterion, increments, max LPF, completion, mode used) and the curve PNG."""
import json, os, sys
import numpy as np


def parse_sta(path):
    lpf = []
    if not os.path.exists(path):
        return np.array(lpf)
    for ln in open(path):
        t = ln.split()
        if len(t) >= 8 and t[0].isdigit() and t[1].isdigit() and 'U' not in t[2]:
            try:
                lpf.append(float(t[6]))
            except ValueError:
                pass
    return np.array([x for x in lpf if np.isfinite(x)])


def riks_limit(lpf, disp):
    if len(lpf) < 3:
        return np.nan, -1, 'too few increments'
    for i in range(1, len(lpf) - 1):
        if lpf[i] >= lpf[i - 1] and lpf[i] > lpf[i + 1]:
            return float(lpf[i]), i, 'limit point'
    if disp is not None and len(disp) == len(lpf):
        kt = np.gradient(lpf, disp)
        k0 = kt[1] if len(kt) > 1 else kt[0]
        idx = np.where(kt < 0.1 * k0)[0]
        if len(idx):
            return float(lpf[idx[0]]), int(idx[0]), 'tangent stiffness < 10% of initial'
    return float(lpf[-1]), len(lpf) - 1, 'no limit point reached (last increment)'


d, tag = sys.argv[1], sys.argv[2]
J = lambda s: os.path.join(d, tag + s)
M = json.load(open(J('_mesh.json')))
lpf = np.r_[0.0, parse_sta(J('.sta'))]
disp = None
if os.path.exists(J('_res.npz')):
    R = dict(np.load(J('_res.npz'), allow_pickle=True))
    if 'rk_padU3_mean' in R:
        disp = -np.asarray(R['rk_padU3_mean'], float)
        if 'rk_lpf_hist' in R and len(R['rk_lpf_hist']):
            lpf = np.asarray(R['rk_lpf_hist'])[:, 1]
        n = min(len(lpf), len(disp)); lpf, disp = lpf[:n], disp[:n]
lam, idx, how = riks_limit(lpf, disp)
sta = open(J('.sta')).read() if os.path.exists(J('.sta')) else ''
out = dict(tag=tag, part=M['part'], riks=M.get('riks'), lambda_nl=lam, idx=idx, criterion=how, n_inc=int(len(lpf) - 1),
           terminated=next((w for w in ('past_limit', 'time_limit', 'manual') if os.path.exists(os.path.join(d, 'TERMINATED_' + w))), None),
           lpf_max=float(np.max(lpf)) if len(lpf) else None, completed='COMPLETED SUCCESSFULLY' in sta,
           lpf=lpf.tolist(), disp=None if disp is None else disp.tolist())
json.dump(out, open(J('_riks.json'), 'w'), indent=1, default=float)
try:
    import matplotlib; matplotlib.use('Agg'); import matplotlib.pyplot as plt
    fig, ax = plt.subplots(figsize=(6, 4))
    x = disp if disp is not None else np.arange(len(lpf))
    ax.plot(x, 0.2 * lpf, '-'); ax.plot(x[idx], 0.2 * lam, 'o', mec='k') if idx >= 0 else None
    ax.set_xlabel('pad displacement (mm)' if disp is not None else 'increment'); ax.set_ylabel('P = LPF·P0 (kN)')
    ax.set_title('%s: λ_nl = %.3f (%s)' % (tag, lam, how), fontsize=8); ax.grid(alpha=0.3)
    os.makedirs(os.path.join(d, 'images'), exist_ok=True); fig.tight_layout(); fig.savefig(os.path.join(d, 'images', tag + '_riks.png'), dpi=100)
except Exception as e:   # noqa: BLE001
    print('plot skipped', e)
print('RIKS', json.dumps({k: out[k] for k in ('tag', 'lambda_nl', 'criterion', 'n_inc', 'lpf_max', 'completed')}, default=float))
