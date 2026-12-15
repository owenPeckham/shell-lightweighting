"""regate.py <run_dir> <job> -- apply the current S1 pad gate (mesh pad area vs the source surface's pad area, +-1 %) to
a mesh written before the gate changed; updates <job>_mesh.json (keeps the old gate under S1_gate_old) and writes
MESH_OK if every gate passes.  No remeshing: the .inp is unchanged."""
import json, os, sys
import numpy as np, trimesh
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import lw_mesh
from a5_common import PARTS
d, job = sys.argv[1], sys.argv[2]
J = os.path.join(d, job + '_mesh.json'); M = json.load(open(J))
G = PARTS[M['part']]
src = M['src']
m = trimesh.load(src, process=True, force='mesh') if not src.lower().endswith(('.step', '.stp')) else lw_mesh.tessellate_step(src)[0]
M['S0']['pad_area_src_mm2'] = lw_mesh.pad_area_surface(m, G)
M['S1_gate_old'] = dict(M['S1_gate'])
M['S1_gate'].pop('pad_area_1pct', None)
M['pad_area_rel_nominal'] = M['pad_area'] / G['pad_area'] - 1
M['pad_area_rel_src'] = M['pad_area'] / M['S0']['pad_area_src_mm2'] - 1
TOL = float(sys.argv[3]) if len(sys.argv) > 3 else 0.01          # D6b: 0.03 where the mesh cannot follow the footprint line
M['pad_gate_tol'] = TOL
M['S1_gate']['pad_area_vs_src_1pct'] = abs(M['pad_area_rel_src']) <= TOL
M['S1_pass'] = bool(all(v for v in M['S1_gate'].values() if v is not None)) and os.path.exists(os.path.join(d, job + '.inp'))
M['regated'] = 'regate.py (pad gate vs source surface)'
json.dump(M, open(J, 'w'), indent=1, default=float)
print(job, 'pad mesh %.2f src %.2f nominal %.0f -> rel src %+.3f%%, nominal %+.2f%%; S1_pass %s' % (
    M['pad_area'], M['S0']['pad_area_src_mm2'], G['pad_area'], 100 * M['pad_area_rel_src'], 100 * M['pad_area_rel_nominal'], M['S1_pass']))
if M['S1_pass']:
    open(os.path.join(d, 'MESH_OK'), 'w').close()
