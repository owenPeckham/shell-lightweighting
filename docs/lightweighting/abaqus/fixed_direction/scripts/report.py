"""report.py -- docs/lightweighting/abaqus/report.html from results.csv and runs/ (python only, no licence).

Self-contained page: every number, verdict and chart is generated from the files, so it can be rebuilt at any time
(the feeder does it every cycle). Nothing is recomputed except P_cap = P0 min(lambda1, lambda_S, lambda_NL).
  python report.py [--runs DIR] [--csv ../results.csv] [--out ../report.html]"""
import argparse, base64, csv, glob, html, json, os, time

HERE = os.path.dirname(os.path.abspath(__file__))
P0 = 0.2
NAME = {'solidstl': 'Solid', 'cshell-default': 'cshell', 'cshell-uniformwall2': 'Uniform shell', 'dshell-rw2_default': 'dshell',
        'cshell-dfamon': 'cshell with print rules', 'mbbfix-uniform': 'uniform shell', 'mbbfix-regions': 'per-region shell', 'mbbfix-graded': 'graded shell'}
PART = {'cantilever': 'Cantilever', 'lbracket': 'L-bracket', 'mbb': 'MBB'}
ORDER = [('cshell-default', 'cantilever'), ('cshell-dfamon', 'cantilever'), ('cshell-default', 'lbracket'), ('cshell-dfamon', 'lbracket'),
         ('cshell-uniformwall2', 'lbracket'), ('dshell-rw2_default', 'lbracket')]
SERIES = {'solidstl': 1, 'cshell-default': 2, 'cshell-uniformwall2': 3, 'dshell-rw2_default': 4}
THESIS_P = {'cantilever': {'B': 0.610, 'C': 0.606}, 'lbracket': {'B': 0.740, 'C': 0.639}}
E = html.escape


def num(r, k):
    v = (r or {}).get(k, '')
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def f(v, n=3):
    return '–' if v is None else ('%.*g' % (n, v) if abs(v) < 1000 else '%.0f' % v)


def fx(v, d=2):
    return '–' if v is None else '%.*f' % (d, v)


def pct(v, d=1):
    return '–' if v is None else '%+.*f %%' % (d, 100 * v)


def load(a):
    with open(a.csv, encoding='utf-8') as fh:
        R = {r['tag']: r for r in csv.DictReader(fh)}
    K = {}
    for p in glob.glob(os.path.join(a.runs, '*_riks?', '*_riks.json')):
        j = json.load(open(p)); t = j['tag']; b = t[:-6]
        if '_mbb_' not in t:
            K[(b.rsplit('_s', 1)[0], t[-1])] = j
    return R, K


def verdict(r):
    """(class, text) at the primary level, under the study's definitions (D14, D19, D20)"""
    if not r or num(r, 'c_ratio') is None:
        return 'wait', 'No result yet'
    if r.get('lambda1_ratio_valid') != 'True':
        return 'wait', 'λ₁ not valid yet'
    ok = num(r, 'c_ratio') <= 1 and num(r, 'lambda1_ratio') >= 1
    conv = r.get('converged_2pct')
    if not ok:
        return 'bad', 'Fails' + ('' if conv in ('True', '') else ' (not mesh-converged)')
    return ('good', 'Meets both') if conv == 'True' else ('warn', 'Meets both, not mesh-converged')


ICON = {'good': '✓', 'bad': '✕', 'warn': '!', 'wait': '…'}


def badge(c, t):
    return '<span class="b %s"><i>%s</i>%s</span>' % (c, ICON[c], E(t))


def dots(rows):
    """two panels (c/c0, lambda1/lambda1_0), one row per design: Abaqus and the design tool"""
    W, lh, top, left, pw, gap = 860, 46, 44, 190, 290, 60
    H = top + lh * len(rows) + 34
    s = ['<svg viewBox="0 0 %d %d" role="img" aria-label="Compliance and buckling ratios, Abaqus against the design tools">' % (W, H)]
    for k, (key, tool, title, lo, hi, ticks) in enumerate((
            ('c_ratio', 'tool_c_ratio', 'c/c₀ (must be ≤ 1)', 0.94, 1.01, (0.94, 0.96, 0.98, 1.0)),
            ('lambda1_ratio', 'tool_lambda1_ratio', 'λ₁/λ₁,₀ (must be ≥ 1)', 0.8, 1.8, (0.8, 1.0, 1.2, 1.4, 1.6, 1.8)))):
        x0 = left + k * (pw + gap); X = lambda v: x0 + pw * (min(max(v, lo), hi) - lo) / (hi - lo)
        s.append('<text class="t" x="%g" y="18">%s</text>' % (x0, title))
        for t in ticks:
            s.append('<line class="%s" x1="%g" x2="%g" y1="%d" y2="%d"/><text class="a" text-anchor="middle" x="%g" y="%d">%g</text>'
                     % ('lim' if t == 1 else 'g', X(t), X(t), top - 12, H - 30, X(t), H - 12, t))
        for i, (d, p, r) in enumerate(rows):
            y = top + lh * i + 14
            if k == 0:
                s.append('<text class="n" x="0" y="%d">%s</text><text class="a" x="0" y="%d">%s</text>' % (y, E(NAME[d]), y + 15, PART[p]))
            v, w = num(r, key), num(r, tool)
            if w is not None:
                s.append('<rect class="s2" x="%g" y="%g" width="9" height="9" transform="rotate(45 %g %g)" data-tip="%s %s, design tool: %.3f"/>'
                         % (X(w) - 4.5, y - 6.5, X(w), y - 2, E(NAME[d]), PART[p], w))
            if v is not None:
                s.append('<circle class="s1" cx="%g" cy="%g" r="6" data-tip="%s %s, Abaqus: %.3f"/><text class="v" text-anchor="middle" x="%g" y="%g">%.3f</text>'
                         % (X(v), y - 2, E(NAME[d]), PART[p], v, X(v), y + 19, v))
    s.append('</svg>')
    return '<div class="leg"><span><i class="dot c1"></i>Abaqus, thesis supports</span><span><i class="dia c2"></i>Design tool, its own supports</span></div><div class="sc">' + ''.join(s) + '</div>'


def riks_chart(part, K):
    cur = [(d, K[(b, t)]) for (b, t) in sorted(K) for d in [b[:-len(part) - 1]] if t == 'A' and b.endswith('_' + part) and d in SERIES and K[(b, t)].get('disp')]
    cur.sort(key=lambda z: SERIES[z[0]])
    for q, (d, j) in enumerate(cur):            # after the peak, show the fall to 75 % of it (beyond that the L-bracket snaps back)
        if j['criterion'] == 'limit point':
            e = next((i for i in range(j['idx'], len(j['lpf'])) if j['lpf'][i] < 0.75 * j['lambda_nl']), len(j['lpf']))
            cur[q] = (d, dict(j, lpf=j['lpf'][:e], disp=j['disp'][:e]))
    if not cur:
        return '<p class="m">No load–displacement curve yet for the %s.</p>' % PART[part]
    W, H, l, b, t, rr = 640, 330, 52, 46, 14, 20
    xm = max(max(j['disp']) for _, j in cur) * 1.04; ym = max(max(j['lpf']) for _, j in cur) * 1.12
    X = lambda v: l + (W - l - rr) * v / xm; Y = lambda v: H - b - (H - b - t) * v / ym
    step = lambda m: next(q for q in (0.1, 0.2, 0.5, 1, 2, 5, 10, 20, 50) if m / q <= 6)
    s = ['<svg viewBox="0 0 %d %d" role="img" aria-label="Riks load paths, %s">' % (W, H, PART[part])]
    q = step(ym); v = 0
    while v <= ym:
        s.append('<line class="g" x1="%d" x2="%d" y1="%g" y2="%g"/><text class="a" text-anchor="end" x="%d" y="%g">%g</text>' % (l, W - rr, Y(v), Y(v), l - 7, Y(v) + 4, v)); v = round(v + q, 6)
    q = step(xm); v = 0
    while v <= xm:
        s.append('<text class="a" text-anchor="middle" x="%g" y="%d">%g</text>' % (X(v), H - b + 18, v)); v = round(v + q, 6)
    s.append('<text class="a" text-anchor="middle" x="%g" y="%d">Pad displacement (mm)</text><text class="a" transform="translate(13 %g) rotate(-90)" text-anchor="middle">Load factor on P₀ = 200 N</text>'
             % ((l + W - rr) / 2, H - 6, (t + H - b) / 2))
    for d, j in cur:
        n = SERIES[d]; pts = list(zip(j['disp'], j['lpf']))
        s.append('<polyline class="l%d" points="%s"/>' % (n, ' '.join('%.1f,%.1f' % (X(x), Y(y)) for x, y in pts)))
        for x, y in pts[::max(1, len(pts) // 60)]:
            s.append('<circle class="hit" cx="%.1f" cy="%.1f" r="9" data-tip="%s: factor %.2f at %.1f mm"/>' % (X(x), Y(y), E(NAME[d]), y, x))
        i = j['idx']
        if 0 <= i < len(pts) and j['criterion'] == 'limit point':
            s.append('<circle class="p%d" cx="%.1f" cy="%.1f" r="5" data-tip="%s: limit load factor %.2f"/>' % (n, X(pts[i][0]), Y(pts[i][1]), E(NAME[d]), j['lambda_nl']))
    s.append('</svg>')
    leg = ''.join('<span><i class="ln c%d"></i>%s: %s</span>' % (SERIES[d], E(NAME[d]), ('limit at %.2f' % j['lambda_nl']) if j['criterion'] == 'limit point'
                  else 'no limit reached, at least %.2f' % j['lpf_max']) for d, j in cur)
    return '<div class="leg">%s</div><div class="sc">%s</div>' % (leg, ''.join(s))


def table(head, rows, cls=''):
    return '<div class="sc"><table class="%s"><thead><tr>%s</tr></thead><tbody>%s</tbody></table></div>' % (
        cls, ''.join('<th>%s</th>' % h for h in head), ''.join('<tr>%s</tr>' % ''.join('<td>%s</td>' % c for c in r) for r in rows))


CSS = """:root{--bg:#f9f9f9;--s:#fff;--t:#191919;--u:#666;--g:#e7e7e7;--ax:#c2c2c2;--c1:#257de0;--c2:#f47230;--c3:#00b894;--c4:#f2a600;--good:#0aac23;--warn:#fbb315;--bad:#dc3c3d}
@media(prefers-color-scheme:dark){:root{--bg:#0b0b0b;--s:#191919;--t:#efefef;--u:#9c9c9c;--g:#303030;--ax:#474747;--c1:#338ced;--c2:#e76624;--c3:#00a888;--c4:#d28e05}}
*{box-sizing:border-box}body{margin:0;background:var(--bg);color:var(--t);font:16px/1.55 system-ui,sans-serif}main{max-width:960px;margin:auto;padding:28px 18px 70px}
h1{font-size:1.7rem;line-height:1.25;margin:0 0 6px}h2{font-size:1.25rem;margin:38px 0 8px}h3{font-size:1.02rem;margin:22px 0 6px}p{margin:8px 0;max-width:74ch}.m{color:var(--u)}
.card{background:var(--s);border:1px solid var(--g);border-radius:8px;padding:16px;margin:12px 0}svg{width:100%;min-width:600px;height:auto;display:block}.sc{overflow-x:auto}
table{border-collapse:collapse;width:100%;font-size:.9rem;font-variant-numeric:tabular-nums}th,td{text-align:left;padding:7px 10px;border-bottom:1px solid var(--g);vertical-align:top}th{color:var(--u);font-weight:600}
.b{white-space:nowrap}.b i{font-style:normal;display:inline-block;width:18px;height:18px;line-height:18px;border-radius:50%;text-align:center;font-size:12px;margin-right:6px;color:#fff;background:var(--ax)}.b.good i{background:var(--good)}.b.bad i{background:var(--bad)}.b.warn i{background:var(--warn);color:#0b0b0b}.b.wait i{color:var(--t)}
text{font:12px system-ui,sans-serif;fill:var(--u)}text.n,text.t{font-size:13px;fill:var(--t);font-weight:600}text.v{fill:var(--t)}.g{stroke:var(--g)}.lim{stroke:var(--t);stroke-dasharray:4 3}
.s1{fill:var(--c1);stroke:var(--s);stroke-width:2}.s2{fill:var(--c2);stroke:var(--s);stroke-width:1.5}.hit{fill:transparent}
.l1,.l2,.l3,.l4{fill:none;stroke-width:2;stroke-linejoin:round}.l1{stroke:var(--c1)}.l2{stroke:var(--c2)}.l3{stroke:var(--c3)}.l4{stroke:var(--c4)}.p1{fill:var(--c1)}.p2{fill:var(--c2)}.p3{fill:var(--c3)}.p4{fill:var(--c4)}.p1,.p2,.p3,.p4{stroke:var(--s);stroke-width:2}
.leg{display:flex;flex-wrap:wrap;gap:6px 20px;font-size:.88rem;margin-bottom:8px}.leg i{display:inline-block;margin-right:7px;vertical-align:middle}.dot{width:11px;height:11px;border-radius:50%}.dia{width:9px;height:9px;transform:rotate(45deg)}.ln{width:18px;height:3px}.c1{background:var(--c1)}.c2{background:var(--c2)}.c3{background:var(--c3)}.c4{background:var(--c4)}
.gr{display:grid;grid-template-columns:repeat(auto-fit,minmax(270px,1fr));gap:12px}figure{margin:0;background:#fff;border:1px solid var(--g);border-radius:8px;overflow:hidden}figure img{width:100%;display:block}figcaption{background:var(--s);padding:8px 12px;font-size:.86rem}
#tip{position:fixed;pointer-events:none;background:var(--t);color:var(--bg);padding:4px 8px;border-radius:5px;font-size:.82rem;display:none;z-index:9}code{font-size:.87em}"""
JS = """const t=document.getElementById('tip');document.addEventListener('pointermove',e=>{const k=e.target.closest&&e.target.closest('[data-tip]');if(k){t.textContent=k.dataset.tip;t.style.display='block';t.style.left=Math.min(e.clientX+12,innerWidth-t.offsetWidth-8)+'px';t.style.top=(e.clientY-34)+'px'}else t.style.display='none'});"""


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument('--runs', default='/user/work/ub19899/shell-lightweighting/abaqus_fd/runs')
    ap.add_argument('--csv', default=os.path.join(HERE, '..', 'results.csv')); ap.add_argument('--out', default=os.path.join(HERE, '..', 'report.html'))
    ap.add_argument('--left', default='', help='runs still to finish (feeder); empty = complete')
    a = ap.parse_args()
    R, K = load(a); g = lambda d, p, s='s667', bc='': R.get('%s_%s_%s%s' % (d, p, s, bc), {})
    rows0 = [(d, p, g(d, p)) for d, p in ORDER]
    rows = rows0 + [(d, 'mbb', g(d, 'mbb', bc='_fix')) for d in ('mbbfix-uniform', 'mbbfix-regions', 'mbbfix-graded')]      # MBB shells re-optimised with fixed feet
    V = {(d, p): verdict(r) for d, p, r in rows}
    say = lambda c: [('%s %s' % (NAME[d], PART[p])) for d, p, _ in rows if V[(d, p)][0] == c]
    join = lambda x: ', '.join(x[:-1]) + (' and ' if len(x) > 1 else '') + x[-1] if x else 'none'
    h = ['<h1>Do the lightweighted designs still meet the thesis requirements in Abaqus?</h1>',
         '<p class="m">Abaqus re-analysis with the thesis supports. Built %s from <code>results.csv</code>.%s</p>'
         % (time.strftime('%d %b %Y, %H:%M'), '' if not a.left else ' <b>Interim: %s still to finish.</b>' % E(a.left)),
         '<div class="card"><p>Each design must be no more flexible than the original solid (c ≤ c₀) and buckle no earlier (λ₁ ≥ λ₁,₀), while being lighter.</p><p><b>Meet both, mesh-converged:</b> %s.</p>' % E(join(say('good')))]
    for c, t in (('warn', 'Meet both, but the mesh check is not passed'), ('bad', 'Fail at least one'), ('wait', 'Not decided yet')):
        if say(c):
            h.append('<p><b>%s:</b> %s.</p>' % (t, E(join(say(c)))))
    h.append('<p>Every load keeps its direction (decision D21). The MBB shells are the three re-optimised with fixed feet; they have no support-bound or collapse runs.</p></div>')

    h.append('<h2>Stiffness and buckling against the solid</h2><div class="card">%s</div>' % dots(rows0))
    body = []
    for d, p, r in rows:
        ch = num(r, 'dlambda1_vs_finer'); ch = num(r, 'dlambda1_vs_coarser') if ch is None else ch
        body.append([E(NAME[d]) + ', ' + PART[p], pct(None if num(r, 'mass_ratio') is None else num(r, 'mass_ratio') - 1), fx(num(r, 'c_ratio'), 3), fx(num(r, 'lambda1'), 2), fx(num(r, 'lambda1_ratio'), 2),
                     pct(ch, 2), badge(*V[(d, p)])])
    h.append(table(['Design', 'Mass change', 'c/c₀', 'λ₁', 'λ₁/λ₁,₀', 'λ₁ change with mesh', 'Result'], body))

    h.append('<h2>Load capacity</h2><p>P_cap is the applied load times the lowest of three factors: buckling (λ₁), strength (λ_S = 48.3 MPa / σ̄) and collapse with large displacements and plasticity (λ_NL, the first peak of a Riks load path). λ_Y below 1 means first yield before the design load of 200 N.</p>')
    body = []
    for d, p in [('solidstl', 'cantilever'), ('cshell-default', 'cantilever'), ('cshell-dfamon', 'cantilever'), ('solidstl', 'lbracket')] + [x for x in ORDER if x[1] == 'lbracket']:
        r = g(d, p); j = K.get(('%s_%s' % (d, p), 'A')); l1, ls = num(r, 'lambda1'), num(r, 'lambda_S_D1')
        nl = j['lambda_nl'] if j and j['criterion'] == 'limit point' else None
        fac = {k: v for k, v in (('buckling', l1), ('strength', ls), ('collapse', nl)) if v is not None}; gov = min(fac, key=fac.get) if fac else None
        nlt = fx(nl) if nl is not None else ('not run' if d == 'cshell-dfamon' else ('≥ %.2f, no peak' % j['lpf_max'] if j else 'pending'))
        body.append([E(NAME[d]) + ', ' + PART[p], fx(num(r, 'sigma_bar_D1_MPa'), 1), fx(num(r, 'lambda_Y_D1')), fx(l1), fx(ls), nlt, '–' if not gov else '%.3f' % (P0 * fac[gov]), '–' if not gov else gov + ('' if nl is not None else ' (of the factors available)')])
    h.append(table(['Design', 'σ̄ (MPa)', 'λ_Y', 'λ₁', 'λ_S', 'λ_NL', 'P_cap (kN)', 'Governed by'], body))
    for p in ('cantilever', 'lbracket'):
        h.append('<h3>%s: load path to collapse</h3><div class="card">%s</div>' % (PART[p], riks_chart(p, K)))
    h.append('<p class="m">Curves are cut where the load has fallen to 75 %% of its peak. Riks runs use plastic table A and a 0.05 mm imperfection in the shape of the first buckling mode. For the solids, chapter 4 gives the effect of its other two plastic tables: Cantilever %.3f / %.3f kN, L-bracket %.3f / %.3f kN (B / C).</p>'
             % (THESIS_P['cantilever']['B'], THESIS_P['cantilever']['C'], THESIS_P['lbracket']['B'], THESIS_P['lbracket']['C']))

    h.append('<h2>How much do the bolt supports matter?</h2><p>The real bolts lie between two limits used in chapter 4: “min” lets the hole walls deform, “max” also clamps a 16 mm washer ring. Each design is compared with the solid under the same support.</p>')
    body = []
    for d, p in [x for x in ORDER if x[0] != 'cshell-dfamon']:
        cells = []
        for bc in ('_min', '', '_max'):
            r = g(d, p, bc=bc); c, l = num(r, 'c_ratio'), num(r, 'lambda1_ratio')
            cells.append('pending' if c is None or l is None else '%.3f / %.2f %s' % (c, l, badge(*(('good', 'meets') if c <= 1 and l >= 1 else ('bad', 'fails')))))
        body.append([E(NAME[d]) + ', ' + PART[p]] + cells)
    h.append(table(['Design (c/c₀ / λ₁/λ₁,₀)', 'Min support', 'Thesis support', 'Max support'], body))

    fig = []
    for d, p in [('solidstl', 'cantilever'), ('cshell-default', 'cantilever'), ('solidstl', 'lbracket')] + [x for x in ORDER if x[1] == 'lbracket' and x[0] != 'cshell-dfamon']:
        r = g(d, p); t = r.get('lambda1_source'); k = int(num(r, 'n_rim_modes_below') or 0) + 1
        q = os.path.join(a.runs, t or '', 'images', '%s_mode%d.png' % (t, k))
        if t and os.path.exists(q):
            fig.append('<figure><img alt="First buckling mode, %s %s" src="data:image/png;base64,%s"><figcaption>%s, %s: λ₁ = %.2f</figcaption></figure>'
                       % (E(NAME[d]), PART[p], base64.b64encode(open(q, 'rb').read()).decode(), E(NAME[d]), PART[p], num(r, 'lambda1')))
    h.append('<h2>First buckling modes</h2><p class="m">Colour is relative displacement and the shape is exaggerated. A design is missing here if its governing mode was not among the first three drawn.</p><div class="gr">%s</div>' % ''.join(fig))

    h.append('<h2>How far to trust this</h2>')
    ck = []
    for p, ct, lt in (('cantilever', 159.954, 3.2849), ('lbracket', 844.895, 10.312)):
        r = g('solidstl', p); ck.append(['Solid %s against the thesis' % PART[p], 'c %s (thesis %.2f), λ₁ %s (thesis %.2f)' % (fx(num(r, 'c_Nmm')), ct, fx(num(r, 'lambda1')), lt), '%s, %s' % (pct(num(r, 'c_vs_thesis')), pct(num(r, 'lambda1_vs_thesis')))])
    for p, mn, mx in (('cantilever', 245.12, 139.28), ('lbracket', 1162.7, 767.41)):
        x, y = g('solidstl', p, bc='_min'), g('solidstl', p, bc='_max')
        ck.append(['Solid %s, min and max supports against chapter 4' % PART[p], 'c %s / %s (chapter 4: %.1f / %.1f)' % (fx(num(x, 'c_Nmm'), 1), fx(num(y, 'c_Nmm'), 1), mn, mx), '%s, %s' % (pct(num(x, 'c_vs_thesis')), pct(num(y, 'c_vs_thesis')))])
    h.append(table(['Check', 'Values (c in N·mm)', 'Difference'], ck))
    x, y = g('cshell-uniformwall2', 'lbracket', 's1'), g('cshell-uniformwall2', 'lbracket')
    h.append('<h3>Definitions that affect the result</h3><ul><li><b>Buckling modes at the bolt holes are left out of λ₁.</b> The rigid support makes a stress spike on the hole rim, and some low “modes” are only that spike. They change with the mesh: for the uniform shell the raw lowest mode is %s on the coarse mesh and %s on the fine one, while the first mode away from the holes is %s and %s. λ₁ is the lowest mode with at most half its energy within 2 mm of the hole walls. Raw values are in <code>results.csv</code> (<code>lambda1_raw</code>). Chapter 4 does not use this rule yet.</li>'
             % tuple(fx(num(z, k)) for k, z in (('lambda1_raw', x), ('lambda1_raw', y), ('lambda1', x), ('lambda1', y))))
    h.append('<li><b>Load direction.</b> The pad load is 200 N with a fixed direction, applied as nodal forces. The earlier runs used a pressure that turns with the surface; their results are kept on branch <code>study/abaqus-reanalysis</code>, commit 1830b29.</li><li><b>Mesh.</b> Main results use elements of a third of the wall thickness; “converged” means c and λ₁ change by 2 % or less against the neighbouring mesh.</li><li><b>Outward growth.</b> The designs extend up to 3 mm outside the original solid, which the design tools allow.</li><li>No tests on printed parts are included.</li></ul>')
    z = g('solidstl', 'mbb', bc='_fix'); body = [['Original solid', '–', fx(num(z, 'c_Nmm')), fx(num(z, 'lambda1')), fx(num(z, 'sigma_bar_D1_MPa'))]]
    for d, p, q in rows[len(rows0):]:
        body.append([E(NAME[d]), pct(None if num(q, 'mass_ratio') is None else num(q, 'mass_ratio') - 1), fx(num(q, 'c_Nmm')), fx(num(q, 'lambda1')), fx(num(q, 'sigma_bar_D1_MPa'))])
    h.append('<h2>MBB with fixed feet</h2><p>Feet held in all three directions. σ̄ leaves out the feet (0.8 mm thick) and a 1 mm band. Chapter 4 requirement: c* = 61.657 N·mm, λ* = 14.027.</p>' + table(['Design', 'Mass change', 'c (N·mm)', 'λ₁', 'σ̄ (MPa)'], body))
    h.append('<h2>Data and rebuild</h2><p>All rows: <code>docs/lightweighting/abaqus/results.csv</code>. Decisions D1–D21, job IDs and problems met: <code>STATUS.md</code> in the same folder. Decks and outputs: <code>%s</code>. Rebuild: <code>python docs/lightweighting/abaqus/scripts/report.py</code> on branch <code>study/abaqus-reanalysis</code>.</p>' % E(a.runs))
    page = '<!DOCTYPE html><html lang="en"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>Abaqus re-analysis of the lightweighted designs</title><style>%s</style></head><body><main>%s</main><div id="tip"></div><script>%s</script></body></html>' % (CSS, '\n'.join(h), JS)
    tmp = a.out + '.tmp'; open(tmp, 'w', encoding='utf-8').write(page); os.replace(tmp, a.out)
    print('REPORT %s %.1f MB; ' % (os.path.abspath(a.out), len(page) / 1e6) + '; '.join('%s %s: %s' % (NAME[d], PART[p], V[(d, p)][1]) for d, p, _ in rows))


if __name__ == '__main__':
    main()
