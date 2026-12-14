"""Buckling-mode tags (dshell/modes.py, PLAN_lightweighting §12 B1): classifier on synthetic energies, cavity distance
and surface cells on a synthetic voxel block. Seconds; runs on a login node or laptop."""
import os
import sys
import types

import numpy as np

sys.path.insert(0, os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..")))
from dshell import field, modes  # noqa: E402


def test_classify_synthetic():
    e = np.array([4.0, 3.0, 2.0, 1.0])
    m = modes.classify(e, [1, 1, 0, 0], [0, 0, 0, 1], [1, 1, 4, 4])   # E_v 70 %, V_v 20 %, 10 % near clamps
    assert m["tag"] == "local" and not m["bc"] and m["label"] == "local"
    assert abs(m["void_share"] - 0.7) < 1e-12 and abs(m["bc_share"] - 0.1) < 1e-12
    m = modes.classify(e, [0, 0, 1, 1], [1, 1, 0, 0])           # 30 % near voids, 70 % near clamps
    assert m["tag"] == "global" and m["bc"] and m["label"] == "global + BC"
    m = modes.classify(np.ones(4), [1, 1, 0, 0], [1, 1, 0, 0])  # exactly 50 %: not more than half -> global, no BC
    assert m["tag"] == "global" and not m["bc"]
    m = modes.classify(e, [1, 1, 0, 0], [1, 1, 0, 0], [1, 1, 4, 4])   # local and BC
    assert m["label"] == "local + BC"
    m = modes.classify(e, np.ones(4, bool), np.ones(4, bool))   # all cells near voids: E_v = V_v = 1 -> global + BC
    assert m["label"] == "global + BC"
    m = modes.classify(e, np.zeros(4, bool), np.zeros(4, bool))  # solid: no cavity -> global
    assert m["label"] == "global" and m["void_share"] == 0.0


def test_classify_normalised():
    """local iff E_v > 0.5 and E_v >= 1.5 V_v (energy concentrated near voids beyond their volume share)."""
    rng = np.random.default_rng(0)
    n = 1000
    vol = np.ones(n)
    # thin shell: 90 % of the material within 3 t_min of the cavity, energy spread with the material -> global
    near = np.zeros(n, bool)
    near[:900] = True
    e = rng.uniform(0.9, 1.1, n)
    m = modes.classify(e, near, np.zeros(n, bool), vol)
    assert abs(m["void_volume_share"] - 0.9) < 1e-12 and m["void_share"] > 0.85 and m["tag"] == "global"
    assert 0.9 < m["void_ratio"] < 1.1
    # thick part: 20 % of the material near a small cavity, 80 % of the energy there -> local (ratio 4)
    near = np.zeros(n, bool)
    near[:200] = True
    e = np.where(near, 4.0, 0.25)
    m = modes.classify(e, near, np.zeros(n, bool), vol)
    assert abs(m["void_share"] - 0.8) < 1e-12 and abs(m["void_ratio"] - 4.0) < 1e-12 and m["tag"] == "local"
    # volume weights (fill fractions) enter V_v: same cells, but near-void cells carry little material -> V_v small
    m = modes.classify(np.ones(4), [1, 1, 1, 0], [0, 0, 0, 0], [0.1, 0.1, 0.1, 1.0])
    assert abs(m["void_volume_share"] - 0.3 / 1.3) < 1e-12 and m["tag"] == "local"
    m = modes.classify(np.ones(4), [1, 1, 1, 0], [0, 0, 0, 0], [1.0, 1.0, 1.0, 1.0])     # E_v 0.75 < 1.5 * 0.75
    assert m["tag"] == "global"
    # solid: no cavity -> V_v = 0, E_v = 0 -> global
    m = modes.classify(np.ones(4), np.zeros(4, bool), np.zeros(4, bool), np.ones(4))
    assert m["tag"] == "global" and m["void_volume_share"] == 0.0 and m["void_ratio"] is None


def _block(cavity=True, n=14, h=0.5):
    psi = np.full((n, n, n), 1.0)                    # void outside
    psi[2:-2, 2:-2, 2:-2] = -1.0                     # solid block 10^3
    if cavity:
        psi[6:8, 6:8, 6:8] = 1.0                     # enclosed 2^3 cavity
    grid = types.SimpleNamespace(h=h)
    grid.small_voids = lambda p, vmin: field.PartGrid.small_voids(grid, p, vmin)
    ijk = np.argwhere(psi < 0)
    mesh = types.SimpleNamespace(n_cells=len(ijk), cell_ijk=ijk, grid_shape=psi.shape)
    return grid, psi, mesh


def test_cavity_distance_and_surface():
    grid, psi, mesh = _block(True)
    d, vol = modes.cavity_distance(grid, psi, mesh, 1)
    assert abs(vol - 8 * 0.5 ** 3) < 1e-12
    ijk = mesh.cell_ijk
    nxt = np.where((ijk == [5, 6, 6]).all(1))[0][0]           # face neighbour of the cavity
    corner = np.where((ijk == [2, 2, 2]).all(1))[0][0]
    assert abs(d[nxt] - 0.5) < 1e-6
    assert abs(d[corner] - 0.5 * np.sqrt(3 * 4 ** 2)) < 1e-5
    s = modes.surface_cells(mesh)
    # outer surface of a 10^3 block (10^3 - 8^3 = 488) + the 24 cells facing... the cavity's 6 x 4 face neighbours
    assert len(s) == 488 + 24
    grid, psi, mesh = _block(False)
    d, vol = modes.cavity_distance(grid, psi, mesh, 1)
    assert vol == 0.0 and np.isinf(d).all()
