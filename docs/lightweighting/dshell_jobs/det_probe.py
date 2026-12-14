"""Where does run-to-run roundoff enter? B3 golden: SDF twice, FE twice on one mesh."""
import sys, numpy as np
sys.path.insert(0, ".")
from dshell import config, optimise, fe
cfg = config.load("tests/dshell/golden/b3_column_cm.json", {"verbose": False})
phis, sols = [], []
for i in range(2):
    r = optimise.Run(cfg); r.setup(); phis.append(r.grid.phi.copy())
print("phi identical:", np.array_equal(phis[0], phis[1]), "max diff", np.abs(phis[0] - phis[1]).max())
vf, origin, h = r.grid.fe_fractions(r.grid.phi)
m = fe.VoxelMesh(vf, origin, h)
fixed = np.where(m.X[:, 0] < m.X[:, 0].min() + 1e-9)[0]; tip = np.where(m.X[:, 0] > m.X[:, 0].max() - 1e-9)[0]
for i in range(3):
    s = fe.solve(m, 1760., .42, fixed, tip, np.array([-50., 0, 0]))
    sols.append(s["compliance"]); print("FE", i, repr(s["compliance"]), s["iterations"])
K1 = fe.assemble(m, 1760., .42); K2 = fe.assemble(m, 1760., .42)
print("K identical:", (K1 != K2).nnz == 0)
import pyamg
ml1 = pyamg.smoothed_aggregation_solver(K1, symmetry='hermitian', max_coarse=1000)
ml2 = pyamg.smoothed_aggregation_solver(K1, symmetry='hermitian', max_coarse=1000)
print("AMG P identical:", all((a.P != b.P).nnz == 0 for a, b in zip(ml1.levels[:-1], ml2.levels[:-1])))
