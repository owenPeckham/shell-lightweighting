"""fixed_load.py <deck.inp> [--out new.inp] -- pad pressure -> fixed-direction load (Owen, 2026-12-15: every numerical model).
Replaces '*Dsload / PAD, P, p' in every step by consistent nodal forces f_a = -p int N_a n dA over the undeformed pad (C3D10
faces, 6-point rule, exact for the 6-node face): the same load vector as the pressure in the linear static step, so c is
unchanged, but without the load stiffness that a pressure turning with the surface adds in *Buckle. Idempotent."""
import argparse, json, os, re
import numpy as np
ap = argparse.ArgumentParser(); ap.add_argument('deck'); ap.add_argument('--out'); a = ap.parse_args()
s = open(a.deck).read(); out = a.out or a.deck
LOAD = re.compile(r'\*Dsload(, op=NEW)?\nPAD, P, ([-+0-9.eE]+)\n')
hits = LOAD.findall(s)
assert s.lower().count('*dsload') == len(hits), 'a *Dsload block is not a plain pad pressure'
if not hits:
    assert '** FIXED-DIRECTION PAD LOAD' in s, 'no pad pressure and no fixed-direction marker'
    print('fixed_load: already converted'); raise SystemExit(0)
assert len(set(h[1] for h in hits)) == 1; p = float(hits[0][1])


def block(k):
    k = s.index('\n', k) + 1; return s[k:s.index('\n*', k)]


ints = lambda t: np.array([int(x) for x in re.findall(r'\d+', t)])
N = np.array([[float(x) for x in l.split(',')] for l in block(s.index('*Node\n')).splitlines() if not l.startswith('**')])
xyz = np.zeros((int(N[:, 0].max()) + 1, 3)); xyz[N[:, 0].astype(int)] = N[:, 1:4]
E = ints(block(re.search(r'\*Element, *type=C3D10[^\n]*', s, re.I).start())).reshape(-1, 11)
el = np.zeros((E[:, 0].max() + 1, 10), int); el[E[:, 0]] = E[:, 1:]
FN = {1: (0, 1, 2, 4, 5, 6), 2: (0, 3, 1, 7, 8, 4), 3: (1, 3, 2, 8, 9, 5), 4: (2, 3, 0, 9, 7, 6)}; OPP = {1: 3, 2: 2, 3: 0, 4: 1}
g1, g2, w1, w2 = 0.445948490915965, 0.091576213509771, 0.223381589678011, 0.109951743655322      # degree 4, weights sum to 1
GP = [(g1, g1, w1), (1 - 2 * g1, g1, w1), (g1, 1 - 2 * g1, w1), (g2, g2, w2), (1 - 2 * g2, g2, w2), (g2, 1 - 2 * g2, w2)]
f = {}; g = {}; area = 0.        # f: consistent forces of the pressure; g: int N_a dA
pad = re.search(r'\*Surface, type=ELEMENT, name=PAD\n((?:[^*][^\n]*\n)+)', s).group(1)
for nm, q in re.findall(r'(\S+?), *S([1-4])', pad):
    q = int(q); m = re.search(r'\*Elset, elset=%s\b[^\n]*' % re.escape(nm), s); assert m and 'generate' not in m.group(0), nm
    for e in ints(block(m.start())):
        c = el[e][list(FN[q])]; X = xyz[c]; sgn = np.sign(np.dot(np.cross(X[1] - X[0], X[2] - X[0]), X[0] - xyz[el[e][OPP[q]]]))
        for r, t, w in GP:
            l = 1 - r - t
            Nf = np.array([l * (2 * l - 1), r * (2 * r - 1), t * (2 * t - 1), 4 * l * r, 4 * r * t, 4 * t * l])
            dr = np.array([1 - 4 * l, 4 * r - 1, 0, 4 * (l - r), 4 * t, -4 * t]); dt = np.array([1 - 4 * l, 0, 4 * t - 1, -4 * r, 4 * r, 4 * (l - t)])
            nA = sgn * np.cross(dr @ X, dt @ X) * w / 2; area += np.linalg.norm(nA)
            for n, v in zip(c, Nf): f[n] = f.get(n, 0.) - p * v * nA; g[n] = g.get(n, 0.) + v * np.linalg.norm(nA)
F = np.array(list(f.values())); tot = F.sum(0); inst = re.search(r'\*Instance, name=([^,\n]+)', s).group(1)
if abs(np.linalg.norm(tot) - p * area) > 1e-3 * p * area or abs(np.linalg.norm(tot) - 200.) > 0.5:
    # exported voxel surfaces: slightly tilted facets at the pad edge. Uniform traction along the pad axis, scaled to exactly 200 N
    k = np.abs(tot).argmax(); assert np.abs(np.delete(tot, k)).max() < 0.02 * abs(tot[k]) and abs(np.linalg.norm(tot) - 200.) < 6., 'pad force %s: not a near-flat pad' % tot
    print('fixed_load: pad not exactly flat (pressure resultant %s N): uniform traction along axis %d, 200 N' % (tot.round(3), k + 1))
    d = np.zeros(3); d[k] = np.sign(tot[k]); f = {n: 200. * v / area * d for n, v in g.items()}; tot = np.array(list(f.values())).sum(0)
assert abs(np.linalg.norm(tot) - 200.) < 0.5, tot
C = ''.join('%s.%d, %d, %.9g\n' % (inst, n, i + 1, v[i]) for n, v in sorted(f.items()) for i in range(3) if abs(v[i]) > 1e-12)
s = LOAD.sub(lambda m: '** FIXED-DIRECTION PAD LOAD (consistent nodal forces of %s)\n*Cload%s\n' % (m.group(2), m.group(1) or '') + C, s)
open(out + '.tmp', 'w').write(s); os.replace(out + '.tmp', out)
J = out[:-4] + '_mesh.json'
if os.path.exists(J):
    M = json.load(open(J)); M.update(load_type='fixed direction', load_total_N=tot.tolist(), load_pad_area_mm2=area); json.dump(M, open(J, 'w'), indent=1)
print('fixed_load: %d step(s), p %g MPa, pad area %.3f mm2, total force [%.4f %.4f %.4f] N, %d nodes' % ((len(hits), p, area) + tuple(tot) + (len(f),)))
