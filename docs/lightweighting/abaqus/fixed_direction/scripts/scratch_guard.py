"""scratch_guard.py -- will another solve's temporary files fit on $WORK? (2026-12-17: the quota filled at 19:24 and killed five jobs)
Out-of-core scratch, measured: 171 GB at 4.57 M nodes -> 40 GB per M nodes; in-core (memory >= 45 GB per M nodes) and Riks runs: about 3 GB."""
import glob, json, os, re, subprocess
LIMIT = 950.; ROOTS = ('/user/work/ub19899/shell-lightweighting/abaqus_fd/runs', '/user/work/ub19899/channel_production_fixes/runs'); TMP = '/user/work/ub19899/tmp'


def sh(c): return subprocess.run(c, shell=True, stdout=subprocess.PIPE, stderr=subprocess.DEVNULL, universal_newlines=True, timeout=120).stdout


def need(mn, mem, riks=False): return 3. if riks or mem >= 45 * mn else 40. * mn


def room(new):
    """(fits, text) for a solve that needs `new` GB; does not fit if the quota cannot be read"""
    m = re.search(r'WORK\s+USR\s+([\d.]+)([MGT])', sh('PATH=$PATH:/usr/local/bin:/user/home/ub19899/bin; user-quota'))
    used = float(m.group(1)) * {'M': 1e-3, 'G': 1., 'T': 1024.}[m.group(2)] if m else None; tag = {}
    for r in ROOTS:
        for f in glob.glob(r + '/*/abq_QUEUED') + glob.glob(r + '/*/abq_JOB'):
            v = open(f).read().split()
            if v: tag[v[-1].split('_')[0]] = os.path.dirname(f)
    plan = cur = 0.
    for l in sh("squeue -u $USER -h -t PD,R -o '%A %j %m %F'").splitlines():
        a, n, mem, j = l.split()
        d = tag.get(j) or tag.get(a)
        if n not in ('lw_abq', 'pf_abq') or not d: continue
        t = os.path.basename(d); mn = json.load(open('%s/%s_mesh.json' % (d, t)))['n_nodes'] / 1e6; g = float(re.sub(r'\D', '', mem)) * (1 if 'G' in mem else 1e-3)
        e = need(mn, g, '_riks' in t); s = 0.
        for i in {a, j}:
            if os.path.isdir('%s/%s' % (TMP, i)): s = float(sh('du -s --block-size=1M %s/%s' % (TMP, i)).split()[0] or 0) / 1024; break
        plan += max(e, s); cur += s
    # compute nodes cannot read the quota: there, everything outside the two run roots and the scratch is taken from the last reading on a login node
    mine = sum(float(x.split()[0]) for x in sh('du -s --block-size=1M %s %s' % tuple(os.path.dirname(r) for r in ROOTS)).splitlines()) / 1024
    B = os.path.join(os.path.dirname(ROOTS[0]), 'quota_base.json')
    if used is not None: json.dump(dict(other=used - mine - cur), open(B, 'w'))
    elif os.path.exists(B): used = json.load(open(B))['other'] + mine + cur
    else: return False, 'quota not readable'
    tot = used - cur + plan + new
    return tot <= LIMIT, 'used %.0f GB, of which %.0f scratch; planned %.0f + %.0f new -> %.0f of %.0f GB' % (used, cur, plan, new, tot, LIMIT)


if __name__ == '__main__': print(room(0.))
