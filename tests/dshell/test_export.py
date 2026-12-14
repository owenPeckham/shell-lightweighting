"""
Watertight multi-shell export (dshell/export.py, geometry.mesh_to_step):
    python -m pytest tests/dshell/test_export.py -q      (~3 min on one CPU socket; dshell/cluster/cpu_test.sh)

- synthetic psi on a 0.4 mm grid: a 16 mm cube with a sealed box void behind 3-cell (1.2 mm) walls, a sealed sphere
  void, a sub-floor void (0.27 mm3 < 0.5), a free debris island (0.38 mm3) and exact zeros on the cube faces: the raw
  marching cubes is non-manifold; the export is watertight, manifold, consistently oriented, with 3 shells (outer +
  2 voids, negative volume), volume within 1 % of the exact and the field volume; the FWN fallback gives the same;
  the STEP is one valid closed solid with 3 shells and the STL volume
- the tiny lightweight case (B2): final_design.stl passes the checks in the run; `python -m dshell export` rewrites it
  (old one kept as final_design_raw.stl) and records the `final mesh` block
Outputs go to $DSHELL_TEST_OUT (default runs_dshell/LWR_tests, else a temporary directory).
"""
import json
import os
import subprocess
import sys
import tempfile

import numpy as np

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", ".."))
sys.path.insert(0, ROOT)
from dshell import export as E, geometry  # noqa: E402

GOLD = os.path.join(ROOT, "tests", "dshell", "golden")
H = 0.4
LO = np.array([-12.0, -12.0, -12.0])
V_EXACT = 16.0 ** 3 - 13.6 * 13.6 * 8.0 - 4.0 / 3.0 * np.pi          # cube - box void - unit sphere void


def _out():
    d = os.environ.get("DSHELL_TEST_OUT") or (os.path.join(ROOT, "runs_dshell", "LWR_tests")
                                              if os.path.isdir(os.path.join(ROOT, "runs_dshell")) else tempfile.mkdtemp())
    os.makedirs(d, exist_ok=True)
    return d


def synthetic_psi():
    ax = [LO[i] + H * np.arange(61) for i in range(3)]
    P = np.stack(np.meshgrid(*ax, indexing="ij"), -1)

    def box(c, hw):
        q = np.abs(P - np.asarray(c)) - np.asarray(hw)
        return np.linalg.norm(np.maximum(q, 0), axis=-1) + np.minimum(q.max(-1), 0)

    def sph(c, r):
        return np.linalg.norm(P - np.asarray(c), axis=-1) - r
    outer = box([0, 0, 0], [8, 8, 8])                                   # faces on grid nodes: exact zeros
    void_box = -box([0, 0, 2.0], [6.8, 6.8, 4.0])                       # walls 1.2 mm = 3 cells (top, sides)
    void_sph = -sph([0, 0, -5.0], 1.0)
    void_tiny = -sph([0, -5.2, -5.2], 0.4)                              # 0.27 mm3 < void_min 0.5: filled
    island = sph([10.5, 0, 0], 0.45)                                    # 0.38 mm3 free island: dropped
    return np.minimum(np.maximum.reduce([outer, void_box, void_sph, void_tiny]), island)


def _assert_closed(c, shells=3, voids=2):
    assert c["watertight"] and c["winding_consistent"], c
    assert c["edges_not_2"] == 0 and c["degenerate_faces"] == 0 and c["zero_area_faces"] == 0, c
    assert c["shells"] == shells and c["voids"] == voids and c["bodies"] == shells - voids, c
    assert c["outer_volume_mm3"] > 0


def test_raw_marching_cubes_is_broken():
    """The old export (unpadded MC, exact zeros, trimesh merge) of the same field is not a closed 2-manifold."""
    import trimesh
    from skimage.measure import marching_cubes
    psi = synthetic_psi()
    assert (psi == 0).sum() > 1000
    v, f, _, _ = marching_cubes(-psi, 0.0, spacing=(H,) * 3)
    m = trimesh.Trimesh(v + LO, f[:, ::-1], process=True)
    c = E.mesh_checks(m.vertices, m.faces)
    assert c["nonmanifold_edges"] > 0 or not c["watertight"]


def test_synthetic_watertight():
    psi = synthetic_psi()
    V, F, info = E.watertight_mesh(psi, H, LO, 0.5, fallback=False)
    _assert_closed(info)
    assert info["dropped_islands"] == 1 and info["filled_voids"] == 1
    assert len(info["void_volumes_mm3"]) == 2 and abs(info["void_volumes_mm3"][1] - 4 / 3 * np.pi) < 0.5
    assert abs(info["volume_rel_error"]) < 0.01, info["volume_rel_error"]
    assert abs(info["volume_mm3"] / V_EXACT - 1) < 0.01, (info["volume_mm3"], V_EXACT)
    # independent re-check: trimesh's own tests
    import trimesh
    m = trimesh.Trimesh(V, F, process=False)
    assert m.is_watertight and m.is_winding_consistent and m.volume > 0
    vols = sorted(b.volume for b in m.split(only_watertight=False))
    assert vols[0] < 0 and vols[1] < 0 and vols[2] > 0


def test_fallback_fwn():
    psi = synthetic_psi()
    _, _, info = E.watertight_mesh(psi, H, LO, 0.5, fallback="force")
    assert info["method"].startswith("fast-winding-number")
    _assert_closed(info)
    assert abs(info["volume_mm3"] / V_EXACT - 1) < 0.01


def test_stl_and_step_closed_solid():
    d = tempfile.mkdtemp()
    stl, step = os.path.join(d, "s.stl"), os.path.join(d, "s.step")
    info = E.export_design_mesh(synthetic_psi(), H, LO, stl, 0.5)
    rc = info["reloaded_stl"]
    assert rc["watertight"] and rc["winding_consistent"] and rc["edges_not_2"] == 0 and rc["shells"] == 3
    si = geometry.mesh_to_step(stl, step, max_triangles=8000)         # decimated: libigl, still closed
    assert si["closed_solid"] and si["valid"] and si["shells"] == 3 and si["voids"] == 2, si
    assert abs(si["volume_step_mm3"] / si["volume_mm3"] - 1) < 1e-6
    assert abs(si["volume_mm3"] / info["volume_mm3"] - 1) < 0.01      # decimation changes the volume slightly
    shape = geometry.load_step(step)
    from OCP.TopAbs import TopAbs_SOLID, TopAbs_SHELL
    from OCP.TopExp import TopExp_Explorer

    def count(t):
        ex, n = TopExp_Explorer(shape, t), 0
        while ex.More():
            n, _ = n + 1, ex.Next()
        return n
    assert count(TopAbs_SOLID) == 1 and count(TopAbs_SHELL) == 3
    assert geometry.is_valid(shape) and abs(geometry.volume(shape) / si["volume_step_mm3"] - 1) < 1e-6


def test_tiny_run_and_reexport():
    from dshell import optimise
    out = _out()
    name = "B2_slender_lw_export"
    optimise.run(os.path.join(GOLD, "b2_slender_lw.json"), {"output_dir": out, "name": name,
                                                           "report": {"enabled": False, "modes": False}})
    rd = os.path.join(out, name)
    info = json.load(open(os.path.join(rd, "run_info.json")))
    assert info["lightweight"]["accepted"]
    fm = info["final_mesh"]
    assert fm["passed"] and fm["watertight"] and fm["edges_not_2"] == 0, fm
    assert fm["STEP"]["closed_solid"], fm["STEP"]
    import trimesh
    m = trimesh.load(os.path.join(rd, "final_design.stl"), process=True)
    _assert_closed(E.mesh_checks(m.vertices, m.faces), shells=fm["shells"], voids=fm["voids"])
    r = subprocess.run([sys.executable, "-m", "dshell", "export", rd], cwd=ROOT, capture_output=True, text=True)
    print(r.stdout[-2000:], r.stderr[-2000:])
    assert r.returncode == 0
    assert os.path.isfile(os.path.join(rd, "final_design_raw.stl"))
    info2 = json.load(open(os.path.join(rd, "run_info.json")))
    fm2 = info2["final_mesh"]
    assert fm2["passed"] and fm2["STEP"]["closed_solid"]
    assert abs(fm2["volume_mm3"] / fm["volume_mm3"] - 1) < 1e-9          # rebuilt field = the run's field
