# dshell: lightweight and constant-mass variable-thickness shelling (discrete regions)

**Default since 2026-12-14 (LWR study, `docs/lightweighting/PLAN.md`): `objective.type = "lightweight"`**: minimum
mass subject to compliance c <= c\* and lowest positive global buckling factor lambda1 >= lambda\* (see
"Lightweight mode" below), with DfAM features off. The original constant-mass search described next is
`objective.type = "constant_mass"`.

`dshell` (called `vshell` before 2026-10-31) takes a solid STEP part (for example a Fusion generative-design outcome) and its supports and loads. It decides which regions to hollow, sizes their walls, and holds the part's mass at the original value. A hollow design is adopted only if it improves stiffness and/or load capacity. Otherwise the original solid is returned with the reason. Every run writes a PDF report.

It is the standalone successor to the Fusion add-in in `ushell/`. The theory, maths and code walkthrough are in the companion document "vshell: Variable-Thickness Shelling Toolchain - Theory and Operation" (Markdown export: `docs/cshell/reference/vshell_theory_and_operation.md`).

## Install

```
pip install -r dshell/requirements.txt
```

Python 3.10 or newer on Windows, macOS or Linux. OpenCascade comes in through build123d (OCP). No Fusion, CalculiX or GPU is needed.

## Use (from the repository root)

```
python -m dshell faces "examples/parts/Solid L-bracket.step" --png faces.png   # face ids, to pick supports/loads
python -m dshell init  "my part.step"                                           # template config
python -m dshell run   examples/dshell/l_bracket.json                           # optimise + report
python -m dshell run   examples/dshell/l_bracket.json --set search.max_fe_evaluations=6 grid.sdf_mm=0.5
python -m dshell report examples/dshell/runs/L-bracket                          # rebuild report.pdf
```

A config needs only the STEP file, the supports and the loads (paths relative to the config file):

```json
{
  "name": "L-bracket",
  "step_file": "../parts/Solid L-bracket.step",
  "supports": [{"type": "cylinder", "radius": 4.26, "tol": 0.05}],
  "loads": [{"faces": {"type": "plane", "normal": [0, 0, 1], "box": {"x": [-15, 20]}, "extreme": true},
             "force_N": [0, 0, -200]}]
}
```

Supports clamp every node on those faces in all directions (the minimum-stiffness bolt-hole case). All other settings have defaults in `dshell/config.py`: material (PA11), resolution floor (minimum wall) 1.2 mm, no wall bias, grid 0.4 mm (FE 0.8 mm), check grid FE 0.4 mm, FE budget 20 designs (lightweight) or 10 (constant_mass), and the acceptance rule.

More commands:

```
python -m dshell run cfg.json --out runs_dshell/X/L-bracket      # exact run directory (array tasks)
python -m dshell reference cfg.json --out DIR                     # c0, lambda1_0 of the solid on the opt and check grids
python -m dshell run cfg.json --set objective.type=constant_mass  # the original constant-mass search
python -m dshell run cfg.json --set search.mode=uniform           # uniform-shell comparator (k = 0, budget 8)
python -m dshell modes RUN_DIR [...] [--force]                    # buckling modes 1-3 of solid and final (lightweight runs)
python -m dshell report --modes RUN_DIR                           # compute missing modes, then rebuild the report
```

## Lightweight mode (default)

min V(k, s) s.t. c/c\* <= 1/(1+m) and kappa_b lambda1/lambda\* >= 1+m (`requirements.margin` m = 0.02, `buckling.kappa_b` = 1).
c\* and lambda\* are the solid's values on the same grid (relative) unless `requirements.c_star_Nmm` / `requirements.lambda_star`
are given (absolute); both are recorded in `run_info.json` (`lightweight.requirements`) and `summary.json`. There is
no strength constraint: the yield and strength factors sigma_y/sigma_bar and sigma_UTS/sigma_bar (`material.yield_MPa`
36.6, `material.uts_MPa` 48.3; sigma_bar = the 0.995 volume-weighted von Mises quantile, 2 mm BC exclusion) are reported.

**Report (lightweight runs).** The summary and the capacity page (`08_capacity_modes`) show the constraints c/c\* and
lambda1/lambda\* of the solid and the final design (or the rejected best candidate) on the optimisation grid and the
0.4 mm check grid, with c\*, lambda\*, relative/absolute mode, margin and kappa_b; strength appears only as the yield and
strength factors. The heuristic Euler-strut/plate capacities of the constant-mass mode remain as a labelled diagnostic
table on that page. `08a_buckling_modes` shows the first three linear buckling modes (solid row, final row; deformed
surface cells coloured by |phi|) with lambda_j and a tag:

- **local** if the cross-section distortion share D > 0.3 (`dshell/modetag.py`, rule `modetag/1`), else **global**.
  Cells are grouped by region; each strut is sliced along its skeleton into sections one FE cell thick, each joint and
  mount is one group, and a rigid motion a + theta x (x - xbar) is fitted (fill-weighted least squares) to the
  cell-mean mode in every group. D_R = share of region R's fill-weighted sum |phi|^2 not explained by it,
  D = sum_R e_R D_R with e_R = R's share of the modal strain energy U_e = 1/2 phi_e^T K_e phi_e. A strut bow keeps its
  sections rigid (D ~ 0); wall buckling distorts them. Calibration (`tests/dshell/test_modetag.py`, voxel FE, modes
  1-3): solid Euler column and slender square tube (b/t 8) D = 0.000; short square tube with wall buckling (b/t 16)
  D = 1.000, 0.540, 0.540; D_crit = 0.3 between them. Reported per mode: D, the most energetic region (id, kind,
  energy share, D_R), the regions with >= 1 % of the energy, and the former energy shares E_v (within 3 t_min of an
  interior void), V_v (material there) with the former tag `tag_energy` (local iff E_v > 0.5 and E_v >= 1.5 V_v),
  which cannot separate a strut bow from wall buckling in a thin-walled strut. cshell imports the same module and maps
  its elements to a dshell segmentation of the part (`python -m cshell modes <dir> --seg <dshell run dir>`);
- **+ BC** if > 50 % lies within `buckling.exclude_bc_mm` (2 mm) of a clamped node.

The modes come from `python -m dshell modes` (`dshell/modes.py`; `modes.json`, `modes.npz`, `modes.log`), which `run`
calls at the end of every lightweight run (`report.modes`, default true; two extra optimisation-grid analyses). For older
run directories it rebuilds geometry, SDF, segmentation and the final design (k, s, rank order from `run_info.json`)
and repeats FE + LOBPCG; lambda1 must match the run's to 1e-3 relative (`consistent` in modes.json; exit code 2
otherwise). Array over many run directories: `dshell/cluster/modes_report.sh` (usage in the script).

Design (k, s): the first k R-ranked regions (plus mounts) solid, the rest hollow with one common wall s >= `manufacturing.t_min_mm`.
Search (`dshell/lightweight.py`): solid reference; screen `search.n_screen` = 4 k values (k = 0 always) at the floor and at the
wall giving half the hollowable saving; ln-ln fits predict s\*(k); refine the `search.n_refine` = 2 lightest by safeguarded
secant/bisection (stop at `s_tol_mm` 0.05 or `mass_tol` 0.2 % of V0); re-analyse the best design and the solid on the check
grid (FE `check.fe_factor` x `sdf_mm` = 0.4 mm) with m = 0, raising s up to `search.check_steps` = 2 times if it fails.
Accepted only if both grids pass with m = 0 and the saving is positive; otherwise the solid is returned with the reason.
`search.mode = "uniform"` is the uniform-shell comparator: every non-mount region hollow (k = 0), lightest feasible s,
same requirements and acceptance, budget 8.

**Per-region walls (`search.walls = "per_region"`, the default since PLAN §13 C1; `"shared"` = the single wall above).**
After the screen, the `n_refine` = 2 best k (by predicted V\*, then by least violation) get one wall s_r in
[t_floor 1.2 mm, `design.max_offset_mm`] per hollow region: d(x) = sum_r s_r w_r(x), w_r = the region's indicator
(outside the mount zone) blurred like theta, so equal walls reproduce the shared design. Partial cells are smooth in
lightweight mode (`fe.cell_fill = "ramp"`: vf_e = clip(1/2 - psibar_e/H, 0, 1), psibar_e the FE cell's mean level set;
constant_mass keeps the sub-cell mean). Exact gradients (`dshell/sensitivity.py`): dV/ds_r geometric;
dc/ds_r = -sum_e dvf_e/ds_r u_e^T K_e^0 u_e; d ln lambda1/ds_r from the K-normalised mode including the
stress-redistribution term (one adjoint solve K a = d(phi^T K_sigma(u) phi)/du with the static AMG preconditioner); if
lambda2/lambda1 < `search.aggregate_ratio` = 1.01 the p-norm (p = 8) aggregate of the block's positive modes is used
with gamma = mu1/mu~ held, as in cshell. Start: every wall at the screen's s\*(k), an optimality-criteria resize
(s_r x (B_r/B)^0.5, B_r = -dc/ds_r / dV/ds_r: strain energy per unit mass) and up to `wall_scale_steps` = 2 Newton
steps of one scale on the binding requirement; then SLSQP (min V/V0 s.t. g_c, g_l <= -1e-4, scaled walls), at most
`search.max_wall_iterations` = 25 FE evaluations per k. The best feasible design goes through the same check (on a
failure all walls are raised by one factor) and stay-solid rule. Outputs: `regions.csv` `wall_mm`, `history.csv`
(s_min/s_median/s_max, walls `id:mm;...`, aggregate flag, adjoint iterations), `run_info.json`/`summary.json`
(`lightweight.selected.walls`, per-k log in `lightweight.walls`), report page `11a_walls_per_region`. Verification
(`tests/dshell/test_walls.py`): central FD of dV, d ln c, d ln lambda1 and of the aggregate on the coarse L-bracket.

**Mass and strength labels.** `summary.json` `mass`: `solid_g` (B-rep volume x density), `final_g`, `density_g_cm3`,
and `solid_reference_check` against Cantilever 63.5 / L-bracket 43.7 / MBB 88.8 g (1 %; keyed by config name, or a
STEP file `Solid <name>.step`). The reported strength factors are lambda_Y = sigma_y/sigma_bar (`yield_factor`) and
lambda_S = sigma_UTS/sigma_bar (`strength_factor`).

Global buckling (`dshell/buckling.py`): (K + lambda K_sigma) phi = 0 with K_sigma from the homogenised cell-centre stress
(2x2x2 Gauss, trilinear), excluded within `buckling.exclude_bc_mm` = 2 mm of clamped nodes and in cells with fill < 0.1;
largest mu = 1/lambda of (-K_sigma) phi = mu K phi by LOBPCG (block 6, AMG preconditioner of the static solve, warm start
from the solid's modes, relative residual 1e-6; retried with a bigger block, and flagged, if not converged).
The heuristic capacities (strength, Euler struts, local buckling) stay in the outputs as diagnostics.

Verification (`tests/dshell/test_buckling.py`): K_sigma symmetric, zero on translations, equal to the Hessian of the
frozen-stress Green-Lagrange energy (central differences, 1e-13); LOBPCG = ARPACK/LU reference to 6e-10; clamped-free
Euler column +0.24/+0.11/+0.06 % at 2/4/8 cells across; simply supported square plate (hard SS, b/t = 20, 4 cells
through t) -1.5 % (Kirchhoff k = 4; ~1.4 % is transverse shear). With only the mid-plane edge lines supported (soft SS)
the plate gives -5.7 % at b/t = 20 and -2.5 % at b/t = 40: a support boundary layer ~ t/b, not a K_sigma error.

## DfAM (off by default since 2026-12-14)

| Key | Default now | Old value (MJF DfAM) |
|---|---|---|
| `manufacturing.t_min_mm` | 1.2 (resolution floor: 3 cells of the 0.4 mm check grid) | 1.5 |
| `manufacturing.wall_bias_mm` | 0.0 | 0.2 |
| `manufacturing.void_min_mm3` | 0.5 (numerics) | 30 |
| `manufacturing.escape_holes_per_void` | 0 | 2 |

Restore the old behaviour with `--set manufacturing.t_min_mm=1.5 manufacturing.wall_bias_mm=0.2 manufacturing.void_min_mm3=30 manufacturing.escape_holes_per_void=2 objective.type=constant_mass`
(as in `tests/dshell/golden/l_bracket_cm.json`).

## Segmentation thresholds

The two main thresholds are `segmentation.joint_k` (1.6: joint ball radius = joint_k x local radius; decides the
joint/strut split) and `segmentation.min_region_fraction` (0.002: regions smaller than this share of the part volume merge
into neighbours; was hard-coded). `grid.seg_mm` (1.0) sets the skeleton resolution.

## Outputs (`<output_dir>/<name>/`)

`final_design.stl` (the part to print), `final_design.step` (lightweight mode: faceted STEP of the final mesh decimated to <= `export.step_max_triangles` = 200k, or the input STEP when the solid is kept), `history.csv` (one row per FE analysis: stage, k, s, V/V0, c, c/c\*, lambda1, lambda1/lambda\*, PCG and LOBPCG iterations, convergence, static and eigen seconds, peak RSS), `best_candidate.stl`, `original.stl`, `report.pdf`, `plots/*.png`, `summary.json/.txt`, `run_info.json` (with provenance), `regions.csv`, `evaluations.csv`, `mass_sweep.csv`, `escape_holes.csv`, `sensitivity.csv` (decision re-scored for other K_eff and failure stress), `arrays.npz`, `run_log.txt`; lightweight runs also `modes.json`/`modes.npz` (buckling modes 1-3 and tags).

The committed example results are in `examples/dshell/runs/<part>/` (from before the rename, so their texts say `vshell`; no STLs).

## Tests

```
python -m pytest tests/dshell -q             # all (~10 min; on a cluster: sbatch dshell/cluster/cpu_test.sh)
python tests/dshell/compare_runs.py A B --rtol 1e-6   # constant_mass guard (old code is not bit-reproducible run to run:
                                             # pyamg's aggregation setup varies at ~1e-13)
python -m pytest tests/dshell/test_walls.py -s   # per-region walls: FD of the exact gradients, tiny runs (~10 min)
python -m pytest tests/dshell/test_modes.py  # mode tag classifier, cavity distance (seconds)
python tests/dshell/test_basic.py            # element, patch test, beam vs Timoshenko, selectors (~1 min)
python tests/dshell/validate_tubes.py 0.8    # Study 2 tubes vs the paper's Abaqus results (~4 min)
python tests/dshell/validate_thin_wall.py    # thin-wall mesh convergence (~5 min)
```

## Resources

Isambard-AI (aarch64 Grace, one socket; `dshell/cluster/run.sh`, `cpu_test.sh`, `env.sh`; dshell is CPU-only and
mostly single-threaded): constant-mass L-bracket at FE 0.8 mm 6.3 min, 4.0 GB; a solid static solve at FE 0.4 mm
(2.4 M DOF) 1.8 min, 10.7 GB peak. Lightweight evaluations (static + LOBPCG) and the 0.4 mm check: see
`docs/lightweighting/dshell_HANDOVER.md`.

The three Study 1 parts (44-89 g) took 15-23 minutes each on a 0.4 mm grid, peaking at 2.4-4.5 GB of RAM on 2 cores; set grid.sdf_mm=0.5 to roughly halve memory on smaller machines. Most of the time goes on the 10 FE solves, each 30-70 s at 0.3-0.65 million DOF.

## Watertight export (2026-12-14)

`final_design.stl` and `best_candidate.stl` are watertight, manifold multi-shell solids: the outer body plus each sealed void as an inward-facing shell. `final_design.step` is a closed, valid solid. The method (`dshell/export.py`, on by default):

1. pad ψ by one void cell and nudge |ψ| < 1e-3 h off zero;
2. Lewiner marching cubes, split into shells;
3. drop shells (and anything nested in them) under `manufacturing.void_min_mm3`;
4. orient: outer shell positive, voids negative signed volume;
5. check watertightness, manifold edges, winding and volume against the design;
6. fall back to a winding-number signed-distance remesh at h/2 if a check fails.

The STEP is built per shell (`MakeShapeOnMesh` → `MakeSolid` → `ShapeFix_Solid`, BRepCheck). Re-export an existing run with `python -m dshell export <run_dir>`. CGAL alpha-wrap was considered and rejected: it wraps from outside and fills sealed voids. Record and per-run table: `docs/lightweighting/watertight_export.md` (18 accepted study runs: watertight, volume error −0.06 to −0.07 %).
