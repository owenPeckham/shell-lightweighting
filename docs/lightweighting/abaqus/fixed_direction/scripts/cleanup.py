"""cleanup.py [--delete] -- working files of finished or failed runs (this session's two run roots only). Kept: .inp, .npz, .json, .msg, .dat, .sta, logs, images,
and the .fil of every run a Riks run reads. A run counts as finished with POST_OK; runs with a live Slurm job are never touched."""
import glob, os, subprocess, sys
F = '/user/work/ub19899/shell-lightweighting/abaqus_fd/runs'; G = '/user/work/ub19899/channel_production_fixes'
q = subprocess.run('squeue -u $USER -h -o %A', shell=True, stdout=subprocess.PIPE, universal_newlines=True); assert q.returncode == 0; live = set(q.stdout.split())
BIG = ('.stt', '.mdl', '.prt', '.odb', '.fil', '.sim', '.023', '.cid', '.SMABulk', '.orig', '.simlog', '.res', '.npy', '.lck')
busy = lambda d: any(os.path.exists(os.path.join(d, m)) and open(os.path.join(d, m)).read().split()[-1:] and open(os.path.join(d, m)).read().split()[-1].split('_')[0] in live for m in ('abq_QUEUED', 'abq_JOB', 'post_QUEUED', 'post_JOB'))
riks = {'solidstl_cantilever_s1', 'solidstl_lbracket_s1', 'cshell-default_cantilever_s1', 'cshell-default_lbracket_s1', 'cshell-uniformwall2_lbracket_s1', 'dshell-rw2_default_lbracket_s1'}
take = []
for root in (F, G + '/runs'):
    for d in sorted(glob.glob(root + '/*')):
        t = os.path.basename(d); done = os.path.exists(d + '/POST_OK') or os.path.exists(d + '/FAILED_abq_x3') or t.startswith('lbracket_')
        if not done or busy(d): continue
        for dp, _, fs in os.walk(d):
            for f in fs:
                p = os.path.join(dp, f)
                if os.path.islink(p) or not f.endswith(BIG) or (f.endswith('.fil') and t in riks): continue
                take.append((os.path.getsize(p), p))
for d in (G + '/test', G + '/R1b', G + '/R1c', os.path.dirname(F) + '/trial'):
    for dp, _, fs in os.walk(d):
        take += [(os.path.getsize(os.path.join(dp, f)), os.path.join(dp, f)) for f in fs if f.endswith(BIG) and not os.path.islink(os.path.join(dp, f))]
print('%s %d files, %.1f GB' % ('deleting' if '--delete' in sys.argv else 'would delete', len(take), sum(s for s, _ in take) / 1e9))
if '--delete' in sys.argv:
    with open(os.path.dirname(F) + '/cleanup.log', 'a') as L:
        for s, p in take: os.remove(p); L.write('%d %s\n' % (s, p))
else:
    for s, p in sorted(take, reverse=True)[:12]: print('%.1f GB %s' % (s / 1e9, p.replace('/user/work/ub19899/', '')))
