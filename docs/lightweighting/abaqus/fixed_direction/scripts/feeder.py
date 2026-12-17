"""feeder.py -- keep the Abaqus licence cap full until the work list is done (login node, light: squeue + file checks).

Every --interval s:
  1. re-gate meshes that finished but failed only the old nominal-pad rule (regate.py; dshell rows at 3 %, D6b);
  2. create S6 Riks decks (lw_riks.py, tables A, B, C) for linear rows whose post is done, appending them to designs.tsv;
  3. while free tokens (800 - held - pending, abq_tokens.sh) >= one 8-core job (111) and slots allow: submit the next
     ready row (MESH_OK, no ABQ_OK, not queued) in priority order (brief §4): linear S3 rows, then Riks of the solids,
     cshell designs, dshell; memory from the mesh: 1.3 (10 + 25 GB per million nodes), x1.25 for Riks, 32..180 GB;
  4. submit post jobs for rows with ABQ_OK and no POST_OK (driver.sh post).
Stops when the STOP file exists or nothing is left to do or in flight. Log: $WORK/shell-lightweighting/abaqus/feeder.log.
"""
import argparse, glob, json, math, os, re, subprocess, time
import scratch_guard as SG

S = os.path.dirname(os.path.abspath(__file__))
B = '/user/work/ub19899/shell-lightweighting/abaqus_fd'
RUNS = os.path.join(B, 'runs')
TOK8, TOK12 = 111, 135
LOG = os.path.join(B, 'feeder.log')
PY = os.path.join(B, 'venv', 'bin', 'python')


def log(msg):
    line = '%s %s' % (time.strftime('%Y-%m-%dT%H:%M:%S'), msg)
    print(line, flush=True)
    open(LOG, 'a').write(line + '\n')


def sh(cmd, env=None):
    e = dict(os.environ); e.update(env or {})
    r = subprocess.run(cmd, shell=True, capture_output=True, text=True, env=e, cwd=os.path.dirname(os.path.dirname(os.path.dirname(S))))
    return r.stdout.strip() + ((' ERR ' + r.stderr.strip()[-300:]) if r.returncode else '')


def rows():
    out = []
    for ln in open(os.path.join(S, 'designs.tsv')):
        if ln.startswith('#DFAMON '):
            ln = ln[len('#DFAMON '):]                 # dfamon rows: brief §2, last, linear only (priority below)
        if ln.startswith('#') or not ln.strip():
            continue
        t = ln.split()
        if dropped(t[0]):
            continue
        out.append(dict(tag=t[0], part=t[1], src=t[2], scale=t[3], summary=t[4] if len(t) > 4 else '-'))
    return out


def has(tag, f):
    return os.path.exists(os.path.join(RUNS, tag, f))


def queued(tag, st):
    f = os.path.join(RUNS, tag, st + '_QUEUED')
    if not os.path.exists(f):
        return False
    jid = open(f).read().strip()
    return bool(jid) and bool(subprocess.run('squeue -h -j %s' % jid, shell=True, capture_output=True, text=True).stdout.strip())


MAX_ATTEMPTS = 3            # Owen, 17 Dec: a third try, longer and with more memory; at most 370 GB and 72 h per job


def attempts(tag, st):
    f = os.path.join(RUNS, tag, st + '_ATTEMPTS')
    return int(open(f).read().strip() or 0) if os.path.exists(f) else 0


def bump(tag, st):
    os.makedirs(os.path.join(RUNS, tag), exist_ok=True)
    n = attempts(tag, st) + 1
    open(os.path.join(RUNS, tag, st + '_ATTEMPTS'), 'w').write(str(n))
    return n


def parked(tag, st):
    return os.path.exists(os.path.join(RUNS, tag, 'FAILED_%s_x%d' % (st, MAX_ATTEMPTS)))


def park(tag, st):
    open(os.path.join(RUNS, tag, 'FAILED_%s_x%d' % (st, MAX_ATTEMPTS)), 'w').close()
    log('PARKED %s: %s failed %d times; needs a person' % (tag, st, MAX_ATTEMPTS))


def tokens():
    """(held, pending) over ALL Abaqus jobs of the user, and (held, pending) of this study's lw_* jobs"""
    v = [int(x) for x in sh(os.path.join(S, 'abq_tokens.sh')).split()[:4]]
    return v[0], v[1], v[2], v[3]


def pool_free():
    """(free, total) tokens of the university's QXT pool, or None if the licence server does not answer"""
    try:
        out = subprocess.run(['bash', '-lc', 'module load apps/abaqus/2023-1 >/dev/null 2>&1; timeout 60 abaqus licensing dslsstat -usage'],
                             capture_output=True, text=True, timeout=90).stdout
    except subprocess.TimeoutExpired:
        return None
    v = [(int(c[6]), int(c[7])) for c in (ln.split('|') for ln in out.splitlines())
         if len(c) > 7 and c[1].strip() == 'QXT' and c[6].strip().isdigit() and c[7].strip().isdigit()]
    return (sum(t - u for t, u in v), sum(t for t, _ in v)) if v else None


def slots():
    return int(sh("squeue -u $USER -h -r -t PD,R | wc -l") or 0)


def mesh_nodes(tag):
    try:
        return json.load(open(os.path.join(RUNS, tag, tag + '_mesh.json')))['n_nodes']
    except Exception:   # noqa: BLE001
        return 1.5e6


def dropped(tag):
    """D17 (Owen, 15 Dec evening): no work on the MBB, except the solid with fixed feet (D18, <solid>_fix)"""
    return '_mbb_' in tag and not (tag.endswith('_fix') or '_fix_' in tag)


def priority(tag):
    """Owen's order, 15 Dec evening: cshell Cantilever linear > D19 reruns and D18 > L-bracket linear > Riks > dfamon > S5"""
    riks = '_riks' in tag
    tool = 0 if tag.startswith('solid') else (1 if tag.startswith('cshell') else 2)
    if tag.endswith(('_min', '_max')):                  # S5 support bounds (make_bounds.py)
        k = 5
    elif tag.startswith('cshell-dfamon'):
        k = 4
    elif riks:
        k = 3
    elif tag.startswith('cshell-default_cantilever'):
        k = 0
    elif tag.endswith(('_bk1', '_fix')):
        k = 1
    else:
        k = 2
    return (k, ' ABC'.index(tag[-1]) if riks else 0, tool, tag)


def results():
    """results.csv by tag (collect.py, refreshed every cycle): corrected lambda1, its validity (D19), convergence (D14)"""
    import csv
    try:
        with open(os.path.join(S, '..', 'results.csv'), encoding='utf-8') as f:
            return {r['tag']: r for r in csv.DictReader(f)}
    except OSError:
        return {}


def release_after_d19(tag='dshell-rw2_default_lbracket_s444'):
    """Owen, 15 Dec 20:2x: the dshell L-bracket third level is released once every D19 rerun (_bk1) has solved"""
    if has(tag, 'ABQ_OK') or not has(tag, 'HOLD_REASON.txt') or not has(tag, 'FAILED_abq_x2'):
        return
    bk = [r['tag'] for r in rows() if r['tag'].endswith('_bk1')]
    if bk and all(has(t, 'ABQ_OK') for t in bk):
        os.rename(os.path.join(RUNS, tag, 'HOLD_REASON.txt'), os.path.join(RUNS, tag, 'HOLD_REASON_released.txt'))
        os.remove(os.path.join(RUNS, tag, 'FAILED_abq_x2'))
        log('released %s: all %d D19 reruns solved' % (tag, len(bk)))


def trim_pending(cap, total):
    """After the temporary raise: cancel this study's own PENDING Abaqus jobs, lowest priority first, until the study and
    the total fit their caps. Running jobs are left alone. A cancelled row goes back on the list (attempt not counted)."""
    byid = {}
    for r in rows():
        f = os.path.join(RUNS, r['tag'], 'abq_QUEUED')
        if os.path.exists(f):
            byid[open(f).read().strip()] = r['tag']
    pend = [x.split('_')[0] for x in sh("squeue -u $USER -h -n lw_abq -t PD -o '%i'").split()]
    for jid in sorted((j for j in pend if j in byid), key=lambda j: priority(byid[j]), reverse=True):
        held, p, hl, pl = tokens()
        if held + p <= total and hl + pl <= cap:
            return
        tag = byid[jid]; sh('scancel -t PENDING %s' % jid); time.sleep(2)
        n = attempts(tag, 'abq')
        open(os.path.join(RUNS, tag, 'abq_ATTEMPTS'), 'w').write(str(max(0, n - 1)))
        log('trim: cancelled queued %s (%s) to return to %d / %d tokens' % (tag, jid, cap, total))


def crossing(t_end):
    """This study's tokens that may still be held at t_end: running jobs with more time left than that, and all pending"""
    def mins(x):
        d, x = x.split('-') if '-' in x else ('0', x)
        v = [int(i) for i in x.split(':')]
        return int(d) * 1440 + (v[0] * 60 + v[1] if len(v) == 3 else v[0])
    tot = 0
    for ln in sh("squeue -u $USER -h -r -n lw_abq -o '%T %C %L'").splitlines():
        st, c, left = ln.split()[:3]
        if st != 'RUNNING' or (':' in left and time.time() + 60 * mins(left) > t_end):
            tot += TOK12 if c == '12' else TOK8
    return tot


WAITING = set()
PF = '/user/work/ub19899/channel_production_fixes/runs'
SHELLS = ('uniform', 'regions', 'graded')                      # Ch 5 MBB shells re-optimised with fixed feet (issue 6, R3)


def mbb_shells():
    """s1 meshes of the fixed-feet MBB shells -> fixed-feet decks; s667 results taken over from the channel's run directory"""
    have = {ln.split()[0] for ln in open(os.path.join(S, 'designs.tsv')) if ln.strip() and ln[0] != '#'}
    for n in SHELLS:
        b = 'mbbfix-%s_mbb_s1' % n; d = os.path.join(RUNS, b)
        if not has(b, 'MESH_OK') and os.path.exists(os.path.join(d, 'mesh.log')) and 'DONE {' in open(os.path.join(d, 'mesh.log')).read():
            g = json.load(open(os.path.join(d, b + '_mesh.json')))
            bad = [k for k, v in g['S1_gate'].items() if v is False]
            if set(bad) <= {'pad_area_vs_src_1pct'} and abs(g['pad_area_rel_src']) < 0.03:      # the load is set to 200 N whatever the pad area
                open(os.path.join(d, 'MESH_OK'), 'w').close(); log('mesh accepted %s (pad area %+.1f %%)' % (b, 100 * g['pad_area_rel_src']))
        if n == 'graded' and not has(b, 'MESH_OK'): graded_mesh(b, d)
        if has(b, 'MESH_OK') and b + '_fix' not in have:
            res = sh('%s %s %s %s fix' % (PY, os.path.join(S, 'make_bil.py'), RUNS, b)); log('%s: %s' % (b, res))
            if 'ERR' not in res:
                open(os.path.join(S, 'designs.tsv'), 'a').write('%s_fix mbb %s 1 - fix\n' % (b, b))
        o, t = 'mbb_%s_s667_fix' % n, 'mbbfix-%s_mbb_s667_fix' % n
        if os.path.exists(os.path.join(PF, o, 'POST_OK')) and not has(t, 'POST_OK'):
            os.makedirs(os.path.join(RUNS, t), exist_ok=True)
            for f in os.listdir(os.path.join(PF, o)):
                if f.startswith(o) and f.endswith(('.json', '.npz', '.msg', '.dat', '.sta', '.fil', '.inp')):
                    q = os.path.join(RUNS, t, t + f[len(o):])
                    if not os.path.lexists(q): os.symlink(os.path.realpath(os.path.join(PF, o, f)), q)
            for m in ('MESH_OK', 'ABQ_OK', 'POST_OK'): open(os.path.join(RUNS, t, m), 'w').close()
            if t not in have: open(os.path.join(S, 'designs.tsv'), 'a').write('%s mbb %s 0.667 - fix\n' % (t, o))
            log('took over %s as %s' % (o, t))


def graded_mesh(b, d):
    """Owen, 17 Dec: if the coarse graded mesh (envelope 0.02 mm) fails, one more try at 0.04 mm; then go without it"""
    if has(b, 'MESH_GIVEN_UP') or queued(b, 'mesh'): return
    time.sleep(60)
    if queued(b, 'mesh'): return
    ml = os.path.join(d, 'mesh.log')
    if has(b, 'EPS_0.04'):
        open(os.path.join(d, 'MESH_GIVEN_UP'), 'w').close(); log('%s: no usable coarse mesh; the graded shell is reported on its fine mesh only' % b); return
    open(os.path.join(d, 'EPS_0.04'), 'w').close()
    if os.path.exists(ml): os.replace(ml, ml + '.eps002')
    if has(b, 'mesh_QUEUED'): os.remove(os.path.join(d, 'mesh_QUEUED'))
    res = sh('%s mesh' % os.path.join(S, 'driver.sh'), env=dict(ONLY='^%s ' % b, MEM='48G', TIME='14:00:00', MAXK='1', MESH_ARGS='--eps-mm 0.04'))
    log('%s: remesh with envelope 0.04 mm: %s' % (b, res[-60:]))


def mbb_open():
    """MBB work that rows() does not show yet: fine-mesh results still to be taken over, coarse meshes still to come"""
    o = [] if os.path.exists(os.path.join(os.path.dirname(PF), 'driver', 'DONE')) else [n + ' s667' for n in SHELLS if not has('mbbfix-%s_mbb_s667_fix' % n, 'POST_OK')]
    return o + [n + ' s1 mesh' for n in SHELLS if not has('mbbfix-%s_mbb_s1' % n, 'MESH_OK') and not has('mbbfix-%s_mbb_s1' % n, 'MESH_GIVEN_UP')]


def total_cap(now):
    """Owen, 17 Dec: 800 tokens, up to 1,200 while university use is low. Low = at least half of the QXT pool free."""
    p = pool_free()
    if p is None: return 800
    return 1200 if p[0] >= (0.50 if now <= 800 else 0.45) * p[1] else 800


POOL = {'low': False}


def riks_allowed(base):
    """D19/D14: lambda1 valid at s1 and s667 and the pair converged within 2 %"""
    res = results(); prim = re.sub(r'_s\d+$', '_s667', base)
    a_, b_ = res.get(base, {}), res.get(prim, {})
    ok = a_.get('lambda1_valid') == 'True' and b_.get('lambda1_valid') == 'True' and b_.get('converged_2pct') == 'True'
    if not ok and base not in WAITING:
        WAITING.add(base)
        log('riks %s waits: lambda1_valid s1 %s, s667 %s, converged %s' % (base, a_.get('lambda1_valid'), b_.get('lambda1_valid'), b_.get('converged_2pct')))
    return ok


def regate_pending():
    for d in glob.glob(os.path.join(RUNS, '*')):
        tag = os.path.basename(d)
        if dropped(tag):
            continue
        if os.path.exists(os.path.join(d, 'MESH_OK')) or any(os.path.exists(os.path.join(d, x)) for x in os.listdir(d) if x.startswith('MESH_REJECTED')):
            continue
        ml = os.path.join(d, 'mesh.log')
        if not os.path.exists(ml) or 'DONE {' not in open(ml).read():
            continue
        j = json.load(open(os.path.join(d, tag + '_mesh.json')))
        fails = [k for k, v in j.get('S1_gate', {}).items() if v is False]
        if fails and set(fails) <= {'pad_area_1pct', 'pad_area_vs_src_1pct'} and os.path.exists(os.path.join(d, tag + '.inp')):
            tol = '0.03' if tag.startswith('dshell') else '0.01'
            log('regate %s: %s' % (tag, sh('PYTHONPATH=%s %s %s %s %s %s' % (os.path.join(S, 'vendor_ch4', 'a5'), PY, os.path.join(S, 'regate.py'), d, tag, tol))[-200:]))


def finer_pair_base(base):
    """Provisional (Claude, 16 Dec, for unattended running): when s1 is the odd one out but s667 and s444 agree within 2 % in
    c and lambda1, the pair counts as converged and Riks is built at s667. Returns that base or None."""
    r = results().get(re.sub(r'_s\d+$', '_s667', base), {})
    try:
        ok = r.get('lambda1_valid') == 'True' and abs(float(r['dc_vs_finer'])) <= 0.02 and abs(float(r['dlambda1_vs_finer'])) <= 0.02
    except (KeyError, ValueError, TypeError):
        return None
    return r['tag'] if ok else None


def make_riks(riks_bases):
    have = {r['tag'] for r in rows()}
    added = []
    s1_pair_failed = lambda b: results().get(re.sub(r'_s\d+$', '_s667', b), {}).get('converged_2pct') == 'False'
    riks_bases = list(riks_bases) + [x for x in (finer_pair_base(b) for b in riks_bases if b.endswith('_s1') and s1_pair_failed(b)) if x]
    for base in riks_bases:
        if not has(base, 'POST_OK'):
            continue
        for T in 'A':                                      # B/C only by riks_bc_rule (Owen, 15 Dec)
            tag = '%s_riks%s' % (base, T)
            held = tag in have and has(tag, 'FAILED_abq_x2') and has(tag, 'HOLD_REASON.txt') and not has(tag, 'ABQ_OK')
            if (tag in have and not held) or not (base.endswith('_s667') or riks_allowed(base)):
                continue
            old = os.path.join(RUNS, tag, tag + '.inp')
            if held and os.path.exists(old) and not os.path.exists(old + '.held'):
                os.rename(old, old + '.held')               # built before D19; the new deck takes its modes from a valid shift
            res = sh('%s %s %s %s --table %s' % (PY, os.path.join(S, 'lw_riks.py'), RUNS, base, T))
            if 'ERR' in res:
                log('riks deck %s FAILED: %s' % (tag, res[-200:])); continue
            if held:
                for m in ('FAILED_abq_x2', 'HOLD_REASON.txt'):
                    os.remove(os.path.join(RUNS, tag, m))
                log('riks deck %s rebuilt and released: %s' % (tag, res)); continue
            part = json.load(open(os.path.join(RUNS, base, base + '_mesh.json')))['part']
            sc = re.search(r'_s(\d+)$', base).group(1)
            open(os.path.join(S, 'designs.tsv'), 'a').write('%s %s %s %s - riks\n' % (tag, part, base, '1' if sc == '1' else '0.' + sc))
            added.append(tag); log('riks deck %s: %s' % (tag, res))
    return added


def riks_bc_rule(bases, within=1.10):
    """Riks tables B/C for a design only where lambda_nl (table A, a real limit point) is the lowest of lambda1,
    lambda_S (D13, D = 1.0 mm) and lambda_nl, and the next factor is within 10 % of it (Owen, 15 Dec). Solids: never
    (chapter4's B/C values are cited). The decision is written once to <base>_riksA/BC_DECISION.json."""
    have = {r['tag'] for r in rows()}
    for base in bases:
        ra = base + '_riksA'
        dec = os.path.join(RUNS, ra, 'BC_DECISION.json')
        if base.startswith('solid') or os.path.exists(dec) or not has(ra, 'POST_OK'):
            continue
        try:
            rk = json.load(open(os.path.join(RUNS, ra, ra + '_riks.json')))
            lam1 = float(results()[base]['lambda1'])          # corrected by the D19 rerun where there is one
            lamS = 48.3 / json.load(open(os.path.join(RUNS, base, base + '_sigma_D1.json')))['sigma_bar_MPa']
        except Exception as e:   # noqa: BLE001
            continue                                        # base not fully post-processed yet (D13 back-fill)
        lnl = rk['lambda_nl']; f = {'lambda1': lam1, 'lambda_S_D1': lamS, 'lambda_nl_A': lnl}
        nxt = min(v for k, v in f.items() if k != 'lambda_nl_A')
        run = rk.get('criterion') == 'limit point' and lnl <= nxt and nxt / lnl <= within
        if run:
            for T in 'BC':
                t = '%s_riks%s' % (base, T)
                for m in ('FAILED_abq_x2', 'HOLD_REASON.txt'):
                    if has(t, m):
                        os.remove(os.path.join(RUNS, t, m))
                if t not in have:
                    res = sh('%s %s %s %s --table %s' % (PY, os.path.join(S, 'lw_riks.py'), RUNS, base, T))
                    if 'ERR' in res:
                        log('riks deck %s FAILED: %s' % (t, res[-200:])); continue
                    r0 = next(r for r in rows() if r['tag'] == ra)
                    open(os.path.join(S, 'designs.tsv'), 'a').write('%s %s %s %s - riks\n' % (t, r0['part'], base, r0['scale']))
        json.dump(dict(run_BC=run, factors=f, criterion=rk.get('criterion'), within=within), open(dec, 'w'), indent=1)
        log('riks B/C rule %s: %s (factors %s, %s)' % (base, 'RUN B/C' if run else 'skip', {k: round(v, 3) for k, v in f.items()}, rk.get('criterion')))


def first_peak(sta):
    """(number of increments, index of the first local maximum of LPF or None, peak, last LPF) from a Riks .sta"""
    lpf = []
    if os.path.exists(sta):
        for ln in open(sta):
            x = ln.split()
            if len(x) >= 8 and x[0].isdigit() and x[1].isdigit() and 'U' not in x[2]:
                try:
                    lpf.append(float(x[6]))
                except ValueError:
                    pass
    i = next((k for k in range(1, len(lpf) - 1) if lpf[k] >= lpf[k - 1] and lpf[k] > lpf[k + 1]), None)
    return len(lpf), i, (lpf[i] if i is not None else None), (lpf[-1] if lpf else None)


def riks_guard(n_after=10, frac=0.97, margin_min=45):
    """End running Riks jobs gracefully (abaqus terminate over the job's .cid socket; run_abq then extracts):
      'past_limit': >= n_after increments after the first LPF maximum and LPF below frac of it. lambda_nl is that first
      maximum (chapter4 riks_limit), so the rest of the falling branch cannot change it;
      'time_limit': less than margin_min left before the Slurm limit (a job killed at the limit is never extracted)."""
    for r in rows():
        t = r['tag']
        if '_riks' not in t or has(t, 'ABQ_OK') or not queued(t, 'abq') or any(has(t, 'TERMINATED_' + w) for w in ('past_limit', 'time_limit')):
            continue
        jid = open(os.path.join(RUNS, t, 'abq_QUEUED')).read().strip()
        q = subprocess.run('squeue -h -t R -j %s -o %%L' % jid, shell=True, capture_output=True, text=True).stdout.split()
        if not q:
            continue
        tl = q[0]                                                  # D-HH:MM:SS or HH:MM:SS or MM:SS
        d, rest = tl.split('-') if '-' in tl else ('0', tl)
        parts = [int(x) for x in rest.split(':')]
        left_min = int(d) * 1440 + (parts[0] * 60 + parts[1] if len(parts) == 3 else parts[0])
        n, i, peak, last = first_peak(os.path.join(RUNS, t, t + '.sta'))
        why = None
        if i is not None and n - 1 - i >= n_after and last < frac * peak:
            why = 'past_limit'
        elif left_min < margin_min:
            why = 'time_limit'
        if why:
            cmd = 'cd %s && module load apps/abaqus/2023-1 >/dev/null 2>&1; abaqus terminate job=%s' % (os.path.join(RUNS, t), t)
            res = subprocess.run(['bash', '-lc', cmd], capture_output=True, text=True, timeout=180)
            out = (res.stdout + res.stderr).strip()[-160:]
            if 'Sent Terminate' in out:
                open(os.path.join(RUNS, t, 'TERMINATED_' + why), 'w').write('%s incs %d first max %s at %s last %s left %d min\n'
                                                                             % (time.strftime('%FT%T'), n, peak, i, last, left_min))
            log('riks guard %s: %s (incs %d, first max %s, last %s, %d min left): %s' % (t, why, n, peak, last, left_min, out))


def make_bil():
    """D15: a <tag>_bil row for every meshed MBB linear row (and its solid), beside the frictionless-contact result."""
    have = {r['tag'] for r in rows()}
    for r in rows():
        t = r['tag']
        if r['part'] != 'mbb' or any(x in t for x in ('_riks', '_bil', 'diag')) or not has(t, 'MESH_OK') or (t + '_bil') in have:
            continue
        if not os.path.exists(os.path.join(RUNS, t, t + '.inp')):
            continue
        res = sh('%s %s %s %s' % (PY, os.path.join(S, 'make_bil.py'), RUNS, t))
        if 'ERR' in res:
            log('bil deck %s FAILED: %s' % (t, res[-200:])); continue
        open(os.path.join(S, 'designs.tsv'), 'a').write('%s_bil mbb %s %s - bil\n' % (t, t, r['scale']))
        log('bil deck %s_bil: %s' % (t, res))


def d13_backfill():
    """D13 sigma-bar (D = 1.0 mm) for rows post-processed before the D13 step existed (CPU job, no licence)."""
    todo = [r for r in rows() if has(r['tag'], 'POST_OK') and has(r['tag'], r['tag'] + '_field.npz')
            and not has(r['tag'], r['tag'] + '_sigma_D1.json') and not queued(r['tag'], 'd13')]
    if not todo:
        return
    lst = os.path.join(B, 'lists', 'd13_%d.txt' % int(time.time()))
    open(lst, 'w').write(''.join('%s %s\n' % (r['tag'], r['part']) for r in todo))
    code = os.path.realpath(os.path.join(B, 'code', 'LATEST'))
    jid = sh('sbatch --parsable --export=ALL,LW_CODE=%s --job-name=lw_d13 --array=0-%d%%8 %s/run_d13.sh %s'
             % (code, len(todo) - 1, code, lst))
    if jid.isdigit():
        for r in todo:
            open(os.path.join(RUNS, r['tag'], 'd13_QUEUED'), 'w').write(jid)
    log('d13 backfill %d rows: %s' % (len(todo), jid[-120:]))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--interval', type=int, default=180); ap.add_argument('--cap', type=int, default=800)
    ap.add_argument('--slots', type=int, default=48)
    ap.add_argument('--total-cap', type=int, default=800, help='all Abaqus jobs of the user together (rule 7)')
    ap.add_argument('--restore-when', default=None, help='when this file exists, the study cap returns to --restore-cap')
    ap.add_argument('--restore-cap', type=int, default=800)
    ap.add_argument('--raise-until', type=float, default=0, help='epoch: the --cap/--total-cap/--restore-cap raise ends here')
    ap.add_argument('--base-cap', type=int, default=578); ap.add_argument('--base-total', type=int, default=800)
    ap.add_argument('--base-restore', type=int, default=467)
    ap.add_argument('--until', type=float, default=0, help='epoch seconds: return 3 at this time (the Slurm wrapper resubmits)')
    ap.add_argument('--riks-bases', default='solidstl_cantilever_s1,solidstl_lbracket_s1,'
                    'cshell-default_cantilever_s1,cshell-default_lbracket_s1,cshell-uniformwall2_lbracket_s1,'
                    'dshell-rw2_default_lbracket_s1')
    a = ap.parse_args()
    log('feeder start (study cap %d tokens, total cap %d, %d slots%s)' % (a.cap, a.total_cap, a.slots,
        ', restore to %d when %s exists' % (a.restore_cap, a.restore_when) if a.restore_when else ''))
    idle = 0
    while not os.path.exists(os.path.join(B, 'STOP')):
        done = bool(a.restore_when) and os.path.exists(a.restore_when)
        base = a.base_restore if done else a.base_cap
        if a.raise_until and time.time() >= a.raise_until:
            a.cap, a.total_cap, a.restore_cap, a.raise_until = base, a.base_total, a.base_restore, 0
            log('temporary raise over: study cap %d, total cap %d (then %d after ABAQUS_DONE)' % (a.cap, a.total_cap, a.restore_cap))
            trim_pending(a.cap, a.total_cap)
        if a.restore_when and a.cap != a.restore_cap and os.path.exists(a.restore_when):
            log('restore: %s exists -> study cap %d -> %d' % (a.restore_when, a.cap, a.restore_cap)); a.cap = a.restore_cap
        c = total_cap(a.total_cap)
        if c != a.total_cap:
            log('token cap %d -> %d (pool %s)' % (a.total_cap, c, pool_free())); a.total_cap = a.cap = c
            if c == 800: trim_pending(c, c)
        mbb_shells()
        regate_pending()
        make_riks(a.riks_bases.split(','))
        d13_backfill()                                      # no make_bil(): D17
        riks_guard()
        riks_bc_rule(a.riks_bases.split(',') + [re.sub(r'_s1$', '_s667', b) for b in a.riks_bases.split(',')])
        R = rows()
        ready = []
        for r in R:
            t = r['tag']
            if not has(t, 'MESH_OK') or has(t, 'ABQ_OK') or queued(t, 'abq') or parked(t, 'abq'):
                continue
            if attempts(t, 'abq') >= MAX_ATTEMPTS:
                park(t, 'abq'); continue
            ready.append(r)
        ready.sort(key=lambda r: priority(r['tag']))
        pool = pool_free() if ready else None
        low = pool is not None and pool[0] < 0.15 * pool[1]
        if low != POOL['low']:
            POOL['low'] = low
            log('licence pool %s: %d of %d tokens free' % ('LOW, submissions paused' if low else 'ok again', pool[0] if pool else -1, pool[1] if pool else -1))
        for r in ready if not low else []:
            held, pend, held_lw, pend_lw = tokens()
            if a.cap - held_lw - pend_lw < TOK8 or a.total_cap - held - pend < TOK8 or slots() >= a.slots:
                break
            riks = '_riks' in r['tag']
            mn = mesh_nodes(r['tag']) / 1e6
            mem = int(min(96 if riks else 64, max(32, math.ceil(1.3 * (10 + 25 * mn) * (1.25 if riks else 1.0)))))   # out-of-core above (min memory 2-6 GB measured)
            # Sized from measured runs (15 Dec): in-core 41.5 GB per M nodes; up to 2.3 M nodes 48 GB out-of-core took 1.1-2.1 h,
            # so ask for little and start early; above 2.5 M nodes out-of-core timed out, so in-core. Doubled on a retry.
            hrs = 36 if mn > 3 else 24
            if not riks:
                mem = min(96, int(math.ceil(49 * mn))) if mn > 2.5 else int(max(32, math.ceil(28 * mn + 8)))
                hrs = 1 if mn <= 1.1 else math.ceil((2 + 1.5 * mn) * (1.5 if r['tag'].endswith('_min') else 1) if mn > 2.5 else 0.9 + 0.9 * mn)   # measured 16 Dec: 1.7 h at 3.66 M, 1.0-1.2 h at 1.7-2.4 M
                if attempts(r['tag'], 'abq') == 1:
                    hrs *= 2
                elif attempts(r['tag'], 'abq') > 1:          # last try: in-core
                    hrs, mem = 4 * hrs, min(370, int(math.ceil(52 * mn + 14)))
            elif attempts(r['tag'], 'abq'):
                hrs, mem = min(72, 2 ** attempts(r['tag'], 'abq') * hrs), min(370, int(1.5 * mem))
            q = sh("squeue -u $USER -h -r -o '%P %T %j %m'").splitlines()
            if mem > 100 and sum(1 for x in q if ' PENDING lw_abq ' in x and int(re.sub(r'\D', '', x.split()[3]) or 0) > 100) >= 1:
                continue                        # big-node jobs wait for hours: never let them fill the token share
            # 'test' (1 h, 5 jobs per user, one left free): <= 1.1 M nodes on 8 cores; up to 2 M nodes one attempt on 12
            # cores in-core (dshell L-bracket, 1.49 M nodes: 31 min all in, 16 Dec), the normal queue if that overruns
            cores, tok = 8, TOK8
            fits = not riks and not attempts(r['tag'], 'abq') and mn <= 2.45 and not (mn > 1.1 and r['tag'].endswith('_min'))
            test = fits and sum(1 for x in q if x.startswith('test ')) < 5
            if fits and not test:
                continue                        # waits for a 'test' place (an hour at most) rather than half a day in 'short'
            #      # subspace overran 1 h at 1.73 M
            if riks and mn > 1.0 and a.cap - held_lw - pend_lw >= TOK12 and a.total_cap - held - pend >= TOK12:
                cores, tok = 12, TOK12
            if test and mn > 1.1:
                if a.cap - held_lw - pend_lw >= TOK12 and a.total_cap - held - pend >= TOK12:
                    cores, tok, hrs, mem = 12, TOK12, 1, int(math.ceil(49 * mn + 14))
                else:
                    continue
            tim = '%02d:00:00' % min(72, hrs)
            if a.raise_until and time.time() + int(tim[:2]) * 3600 > a.raise_until and crossing(a.raise_until) + tok > base:
                continue                        # what may outlast the raise must fit the normal share
            ok, why = SG.room(SG.need(mn, mem, riks))
            if not ok:
                if WAITING.isdisjoint({'disk ' + r['tag']}): WAITING.add('disk ' + r['tag']); log('disk: %s waits (%s)' % (r['tag'], why))
                continue
            res = sh('%s abq %d' % (os.path.join(S, 'driver.sh'), cores), env=dict(ONLY='^%s ' % r['tag'], MEM='%dG' % mem, TIME=tim, MAXK='1', DFAMON='1', CAP=str(a.total_cap), **({'SBATCH_PARTITION': 'test'} if test else {})))
            if res.strip().split()[-1:] and res.strip().split()[-1].isdigit():
                bump(r['tag'], 'abq')
            else:
                log('SUBMIT FAILED %s: %s -- no further submissions this cycle' % (r['tag'], res[-200:]))
                break
            log('submit %s (%.2f M nodes, %d cores%s, %d GB, %s; study held %d pending %d, all held %d pending %d): %s'
                % (r['tag'], mn, cores, ', test' if test else '', mem, tim, held_lw, pend_lw, held, pend, res[-120:]))
            time.sleep(3)
        # meshes that ended without a mesh (timeout / OOM): resubmit once with 20 h, 64 GB
        for r in R:
            t = r['tag']
            if '_riks' in t or has(t, 'MESH_OK') or queued(t, 'mesh') or parked(t, 'mesh'):
                continue
            d = os.path.join(RUNS, t)
            if not os.path.isdir(d) or any(x.startswith('MESH_REJECTED') for x in os.listdir(d)):
                continue
            ml = os.path.join(d, 'mesh.log')
            if not os.path.exists(ml) or 'DONE {' in open(ml).read():
                continue                                   # never started, or finished (regate handles it)
            if attempts(t, 'mesh') >= MAX_ATTEMPTS:
                park(t, 'mesh'); continue
            res = sh('%s mesh' % os.path.join(S, 'driver.sh'), env=dict(ONLY='^%s ' % t, MEM='64G', TIME='20:00:00', MAXK='1', DFAMON='1'))
            bump(t, 'mesh'); log('mesh resubmit %s (20 h, 64 GB): %s' % (t, res[-80:]))
        sh('%s %s > /dev/null' % (PY, os.path.join(S, 'collect.py')))
        post = [r for r in R if has(r['tag'], 'ABQ_OK') and not has(r['tag'], 'POST_OK') and not queued(r['tag'], 'post')
                and attempts(r['tag'], 'post') < 3]
        if post:
            for r in post:
                if bump(r['tag'], 'post') == 3:
                    log('post of %s: last of 3 attempts' % r['tag'])
            log('post %s: %s' % ([r['tag'] for r in post], sh('%s post' % os.path.join(S, 'driver.sh'), env=dict(DFAMON='1'))[-120:]))
        # held and parked rows are not work in hand; what is left is named in the report
        if int(time.time()) % 7200 < a.interval + 60:                # about every two hours: working files of finished runs
            log('cleanup: ' + sh('%s %s --delete' % (PY, os.path.join(S, 'cleanup.py')))[-80:])
        todo = [r for r in rows() if not has(r['tag'], 'POST_OK') and has(r['tag'], 'MESH_OK') and not parked(r['tag'], 'abq')
                and not (has(r['tag'], 'ABQ_OK') and attempts(r['tag'], 'post') >= 3 and not queued(r['tag'], 'post'))]
        more = mbb_open(); left = ('%d analyses' % (len(todo) + len(more))) if todo or more else ''
        out = sh("%s %s --left '%s'" % (PY, os.path.join(S, 'report.py'), left))
        if 'ERR' in out:
            log('report FAILED: %s' % out[-200:])
        mine = sh("squeue -u $USER -h -o %j | grep '^lw_' | grep -vc '^lw_feeder'")
        # grep -c exits 1 on a zero count, which sh() marks; and follow-on rows (Riks) appear a cycle after their inputs
        idle = idle + 1 if (not todo and not more and (mine.split() or ['0'])[0] == '0') else 0
        if idle >= 3:
            bad = [r['tag'] for r in rows() if (parked(r['tag'], 'abq') and not has(r['tag'], 'HOLD_REASON.txt')) or (has(r['tag'], 'ABQ_OK') and not has(r['tag'], 'POST_OK'))]
            open(os.path.join(B, 'STUDY_DONE'), 'w').write('%s\nfailed twice: %s\n%s\n' % (time.strftime('%FT%T'), bad or 'none', out))
            log('nothing left: feeder stops; failed twice: %s' % (bad or 'none')); log('feeder end'); return 0
        if a.until and time.time() + a.interval > a.until:
            log('feeder deadline reached: the wrapper resubmits'); return 3
        time.sleep(a.interval)
    log('feeder end (STOP file)')
    return 0


if __name__ == '__main__':
    raise SystemExit(main())
