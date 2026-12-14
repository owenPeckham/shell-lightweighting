# Watertight export of dshell designs (2026-12-14)

Owen asked (2026-12-14) for dshell's exported meshes (`final_design.stl`, `best_candidate.stl`) and the STEP files made from them to be closed solids, so that the designs can be re-analysed in Abaqus. A closed solid here means an outer body plus each sealed internal void as an inward-facing shell. Branch `study/lwr-watertight`. Code: `dshell/export.py` and `geometry.mesh_to_step`. Tests: `tests/dshell/test_export.py`.

## What was wrong

`GridField.export_mesh` ran skimage marching cubes on ψ = max(φ − d, −φ − θ r_in) on the 0.4 mm SDF grid, with no padding and with exact zeros left in place, then called `trimesh(process=True)`.

- **Exact zeros:** where ψ = 0 at a grid node, iso-vertices from several cube edges coincide. The vertex merge then joins sheets into edges used by 4 or 6 faces and creates degenerate faces.
- **No padding:** surfaces that touch the grid boundary stay open.
- **Debris:** sub-floor void bubbles and material crumbs come out as separate shells.

Before the fix, job 9413929 found the meshes were not watertight, with 16 to 498 non-manifold edges, 84 to 1375 degenerate faces, and 48 to 712 components (MBB: 160 of them open).

`mesh_to_step` then made a solid from the first shell only. For these meshes `MakeShapeOnMesh` returns loose faces and no shell, so every study STEP had `solid: false`. Those files were faceted surfaces, not solids.

## Method (`dshell/export.py`, on by default for every run)

1. **Pad ψ** by one cell of void, so no surface is cut by the grid boundary.
2. **Nudge** |ψ| < ε to ±ε, with ε = 1e-3 h, keeping the sign (0 counts as void). No iso-vertex then lies on a grid node, and two vertices are never closer than about 1e-3 h. That is 4e-4 mm, more than the float32 resolution of an STL at 300 mm (about 3e-5 mm), so reloading the STL does not merge vertices.
   - The brief suggested ε of about 1e-6 h. That is below float32 resolution, so the larger value was used.
   - The volume change is below ε × area.
3. **Lewiner marching cubes** of −ψ at 0 (`allow_degenerate=False`). The vertices are kept as returned, with no tolerance merge. The output is a closed 2-manifold by construction.
4. **Clean-up:** remove repeated-index and duplicate faces, then split the surface into connected shells and compute each shell's signed volume.
5. **Drop small shells:** every shell with |V| < `manufacturing.void_min_mm3` (0.5 mm³) is dropped. This fills small voids (as the optimiser's numerics already do) and removes small free islands. Any shell nested inside a dropped shell is dropped with it (winding number of the dropped shell). Islands ≥ 0.5 mm³ are kept and counted in `bodies`.
6. **Orient:** one global flip so that the outer body has V > 0 and voids have V < 0. Marching cubes is consistent, so one flip is enough.
7. **Checks** (recorded as `final mesh` in run_info.json and summary.json):
   - every undirected edge is used exactly twice (watertight and manifold);
   - every directed edge is used once (consistent winding);
   - no degenerate or zero-area faces;
   - outer V > 0;
   - volume error against the design volume of the field, Σ clip(½ − ψ/h, 0, 1) h³ (target < 0.5 %);
   - the same checks on the STL as written and reloaded.
8. **Fallback** if a topology check fails (not triggered on any study mesh): the raw mesh from step 3 is re-sampled on an h/2 grid as a signed distance, then steps 1–7 run again. The sign comes from the libigl fast winding number (robust to holes and orientation) and the magnitude from the exact point-mesh distance next to the surface.

**STEP (`geometry.mesh_to_step`):**
- If the STL is not watertight, the old path is used and `closed_solid` is recorded as false.
- Otherwise the mesh is decimated to `export.step_max_triangles` (200 000) with libigl edge collapse, keeping it closed and manifold (pymeshlab quadric decimation with topology preserved is the fallback).
- Each shell becomes a closed `TopoDS_Shell` (`BRepBuilderAPI_MakeShapeOnMesh`, one planar face per triangle, shared edges). All shells go into one `BRepBuilderAPI_MakeSolid`, and `ShapeFix_Solid` orients the outer and inner boundaries.
- Checks: `BRepCheck_Analyzer` validity, and the STEP volume against the decimated mesh volume (|rel| < 1e-3). `closed_solid` = valid, watertight and volume agreement.

**Considered and not used: CGAL alpha wrap** (`~/generative-design/3D_workflow/CGAL_alpha_wrap`). It guarantees a watertight, manifold output, but it wraps the part from outside, so a plain wrap of the whole part fills the sealed internal voids and turns the hollow design solid. The level-set route above produces the voids directly, so neither a wrap per shell nor a separate x86 Docker build was needed.

## Re-export of the study runs

`python -m dshell export <run_dir>` (`dshell/cluster/export.sh`, one directory per array task) does four things:
- it rebuilds the final design field from `config_used.json` and `run_info.json`, using the same rebuild as `python -m dshell modes`;
- it rewrites `final_design.stl` and `final_design.step`;
- it adds `final mesh` to run_info.json and summary.json, and updates the `STEP export` record;
- it keeps the pre-export files once as `final_design_raw.stl`, `final_design_raw.step`, `run_info_raw.json` and `summary_raw.json`.

Only accepted runs are re-exported. Where the solid was kept, the final design is the original STEP.

All 18 accepted run directories were re-exported (array job 9414371, 18/18 completed, about 3.3 min and 5 GB each).
- **Field rebuild:** the rebuilt V/V0 matched the recorded value to about 1e-7 in every run.
- **"Before" columns:** `final_design_raw_checks.json`. Shells there are counted by shared vertex after trimesh's merge, so the non-manifold joins merge sheets. Job 9413929 counted by face adjacency and so got 48 to 712 components.
- **"After" columns:** `final mesh` in run_info.json and summary.json.
- **STEP:** decimated to 200 000 triangles (libigl). BRepCheck reports a valid solid. The STEP volume is the decimated mesh volume, which is 0.05 to 0.12 % below the full STL.

| Run | Before: watertight / shells / non-manifold edges / degenerate faces | After: watertight / shells (voids) / edges ≠ 2 | Volume error vs field | Dropped islands / filled voids | STEP: closed solid / shells / rel. vol. STEP vs mesh |
|---|---|---|---|---|---|
| default/L-bracket | False / 2 / 51 / 84 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| jointk08/L-bracket | False / 2 / 49 / 82 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| jointk32/L-bracket | False / 2 / 47 / 80 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 1e-13 |
| minreg0001/L-bracket | False / 2 / 51 / 84 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| minreg0004/L-bracket | False / 2 / 51 / 84 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| rw2_default/L-bracket | False / 2 / 53 / 86 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 1e-13 |
| rw2_default/MBB | False / 3 / 797 / 1256 | True / 3 (2) / 0 | -0.061 % | 0 / 0 | True / 3 / -1e-14 |
| rw2_jointk08/L-bracket | False / 2 / 47 / 80 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| rw2_jointk08/MBB | False / 3 / 795 / 1254 | True / 3 (2) / 0 | -0.060 % | 0 / 0 | True / 3 / 4e-14 |
| rw2_jointk32/L-bracket | False / 2 / 49 / 82 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| rw2_jointk32/MBB | False / 3 / 803 / 1262 | True / 3 (2) / 0 | -0.058 % | 0 / 0 | True / 3 / 2e-14 |
| rw2_minreg0001/L-bracket | False / 2 / 53 / 86 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 1e-13 |
| rw2_minreg0001/MBB | False / 3 / 797 / 1256 | True / 3 (2) / 0 | -0.061 % | 0 / 0 | True / 3 / -2e-14 |
| rw2_minreg0004/L-bracket | False / 2 / 51 / 84 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |
| rw2_minreg0004/MBB | False / 3 / 795 / 1254 | True / 3 (2) / 0 | -0.062 % | 0 / 0 | True / 3 / 8e-14 |
| rw_sharedwall/L-bracket | False / 2 / 47 / 80 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 1e-13 |
| rw_uniform/L-bracket | False / 2 / 47 / 80 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 1e-13 |
| uniform/L-bracket | False / 2 / 51 / 84 | True / 2 (1) / 0 | -0.073 % | 0 / 0 | True / 2 / 2e-13 |

No study mesh needed the fallback, and no shells were dropped: the optimiser had already filled voids below 0.5 mm³. The defects came only from the exact zeros and the vertex merge. Volume errors are against the field volume Σ clip(½ − ψ/h) h³: −0.06 % for MBB and −0.07 % for L-bracket, from marching cubes cutting across convex edges.

Not re-exported: `best_candidate.stl` of runs that kept the solid. Their final design is the original STEP. New runs write the watertight `best_candidate.stl` and `final_design.stl` themselves.

## Tests
- `tests/dshell/test_export.py`, 5 tests, job 9414261, pass. It uses a synthetic ψ with:
  - a sealed box void behind 3-cell walls;
  - a sealed sphere void;
  - a 0.27 mm³ void (filled) and a 0.38 mm³ island (dropped);
  - exact zeros.

  Checks:
  - the raw marching cubes is non-manifold;
  - the export is watertight, consistently oriented, with 3 shells and both voids at V < 0, and within 1 % of the exact volume;
  - the forced fallback gives the same result;
  - the STEP is 1 solid with 3 shells, valid, with the same volume;
  - the tiny B2 lightweight run writes a passing final mesh and closed STEP;
  - `python -m dshell export` reproduces the volume to 1e-9.
- Full `tests/dshell` suite: job 9414379, 28 passed (43 min), including the constant_mass regression guard. `compare_runs.py` now skips `best.mesh` (the surface statistics changed on purpose).

