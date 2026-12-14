# dshell half of the LWR study: progress log and hand-over

Branch `study/lwr-dshell` (from `study/lightweight-requirements` @ d66c538). Worktree
`/projects/b6bl/owenpeckham.b6bl/home_data/worktrees/shell-lightweighting-dshell`. Bulk outputs in `runs_dshell/`
(-> `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/runs_dshell/`). Machine: Isambard-AI (aarch64
Grace socket, CPU only). Not tested on x86_64 (the code has no architecture- or machine-specific parts).

## What was built

| File | Change |
|---|---|
| `dshell/buckling.py` (new) | K_sigma (8x8 scalar per cell, kron I3; 2x2x2 Gauss, trilinear), mask (fill < 0.1, 2 mm of clamps), LOBPCG + AMG (chunked warm restarts, scale-free residual, retry with 2x block), ARPACK/LU reference, mode energy shares and near-BC flags, warm start by node grid index |
| `dshell/lightweight.py` (new) | lightweight search (reference, screen, refine, check, decide), uniform comparator (`search.mode = "uniform"`), STEP export, `reference()` |
| `dshell/fe.py` | `free_dofs`, `reduce`; `solve(..., f=, keep=)` returns Kff, free, AMG |
| `dshell/optimise.py` | `analyse(fe_k=, buckle=, warm=)`, yield/strength factors, history.csv, wall time + peak RSS in run_info, dispatch to lightweight; constant_mass path unchanged |
| `dshell/config.py` | `objective.type`, `requirements`, `buckling`, `check`, `export`, `search.{mode,n_screen,n_refine,s_tol_mm,mass_tol,check_steps}`, material `yield_MPa`/`uts_MPa`, DfAM defaults, `segmentation.min_region_fraction` |
| `dshell/field.py`, `segment.py`, `geometry.py`, `cli.py`, `report.py`, `util.py` | FE factor per call; exposed threshold; `mesh_to_step` (igl decimate + MakeShapeOnMesh/sewing); `reference` command and `--out`; lightweight summary/figure; `peak_rss_gb` |
| `dshell/cluster/{env.sh,run.sh,cpu_test.sh}` | Slurm wrappers (socket, `--mem` set, TMPDIR on scratch, `/usr/bin/time -v`) |
| `tests/dshell/test_buckling.py`, `test_lightweight.py`, `compare_runs.py`, `golden/*.json` | tests of PLAN §3.5 |
| `docs/lightweighting/dshell_jobs/` | the study's job scripts and probes |

## Log (2026-12-14)

- **P0** (job 9381065): `test_basic.py` 6/6 pass on aarch64. Constant-mass goldens made with the pre-change code
  (`runs_dshell/LWR_golden/{B3_column_cm,L-bracket_cm}`; configs `tests/dshell/golden/*_cm.json` pin the old DfAM
  values). **The old code is not bit-reproducible run to run** (B3 twice: differences ~1e-13; job 9381540: SDF and K
  identical, pyamg SA prolongators differ between identical calls, also with 1 thread), so the guard compares at
  rtol 1e-6 with the CG residual and CG iteration count excluded as solver noise (`tests/dshell/compare_runs.py`).
  Timings: L-bracket constant-mass run at FE 0.8 mm 6.3 min, 4.0 GB peak; solid static at FE 0.4 mm (2.37 M DOF)
  1.8 min, 10.7 GB peak.
- **P1**: `dshell/buckling.py` + `tests/dshell/test_buckling.py`. Euler clamped-free column (L/b = 20): +0.24, +0.11,
  +0.06 % at 2, 4, 8 cells across (converging, <= 3 %). Square SS plate, b/t = 20, 4 cells through t: -1.72 % with
  hard SS (Kirchhoff k = 4; ~1.4 % is transverse shear); with soft SS (mid-plane edge lines only) -5.7 % (b/t 20) and
  -2.5 % (b/t 40), i.e. a ~t/b support boundary layer (probes 9381558, 9381670), so the test uses an exact tangential
  edge constraint and LU/ARPACK. K_sigma symmetric, zero on translations, = Hessian of the frozen-stress Green-Lagrange
  energy to 1e-13; LOBPCG = ARPACK/LU to 6e-10. B3 column through the whole pipeline: lambda1 = 4.35 vs Euler 4.27 (+1.9 %).
- **P1 solids** (array 9381723; `runs_dshell/LWR_P1_ref/<part>/reference.json`):

  | Part | FE mm | DOF | c0 N mm | lambda1_0 | static s | eigen s | peak GB |
  |---|---|---|---|---|---|---|---|
  | Cantilever | 0.8 | 0.52 M | 155.775 | 3.3253 | 15 | 65 | 4.5 |
  | Cantilever | 0.4 | 3.45 M | 158.952 | 3.2702 | 111 | 476 | 16.1 |
  | L-bracket | 0.8 | 0.34 M | 829.02 | 10.0387 | 11 | 46 | 3.2 |
  | L-bracket | 0.4 | 2.37 M | 842.379 | 9.8729 | 81 | 340 | 10.6 |
  | MBB | 0.8 | 0.70 M | 84.583 | 7.4600 | 20 | 92 | 4.8 |
  | MBB | 0.4 | 4.80 M | 85.694 | 7.3298 | 283 | 1294 | 20.7 |

  All eigen-solves converged (rel. residual <= 1e-6). Abaqus (other BCs): 159.76 / 844.57 / 63.05 N mm, 3.19 / 10.32 / 12.12.
- **P3**: lightweight search, uniform comparator, requirements, factors, DfAM defaults, history.csv, STEP export.
  Tests (job 9383791 + 9384606): `pytest tests/dshell` 15 passed; B2 rod tiny case accepted (k = 0, s = 1.2 mm,
  32.1 % saving, both grids pass), B3 column stays solid (c = FL/EA needs the solid's area), uniform mode on B2 runs.
  Constant-mass guard (rtol 1e-6, solver-noise columns excluded): B3 and full L-bracket IDENTICAL vs pre-change goldens.
  Smoke runs (`python -m dshell run examples/dshell/<part>.json`, budget 4, array 9383010): all three ran end to end
  and kept the solid (no budget left to refine). L-bracket, budget 6 with check (job 9383761, 28 min, 12.5 GB):
  **accepted k = 0, s = 1.685 mm, 3.39 % saving**, opt grid c/c* 0.980, lambda1/lambda* 1.695; check grid 0.986, 1.690.
  The STEP export failed there (libigl decimation needs a manifold mesh); fixed with a vertex-clustering fallback
  (job 9385238: 509k -> 164k triangles, 72 s, 860 MB STEP, not a closed solid).

## Cost of one full lightweight run (budget 20 + check), projected from the timings above

Opt-grid evaluation (static + LOBPCG) 65-130 s; reference + sweep + setup ~3 min; check = solid (0.4 mm) + 1-3
design analyses (a design check costs ~1.5x the solid: L-bracket 412 s solid, 671 s design).

| Part | opt grid | check | total | peak memory |
|---|---|---|---|---|
| Cantilever | ~35 min | 10 + 15 x (1-3) min | 1.0-1.5 h | ~20 GB |
| L-bracket | ~30 min | 7 + 11 x (1-3) min | 0.8-1.2 h | ~13 GB |
| MBB | ~40 min | 26 + 35 x (1-3) min | 1.7-2.9 h | ~26 GB |

Production (P5, not launched), from the worktree root:

    sbatch --array=0-2%3 --mem=32G --time=04:00:00 --job-name=lwr_dshell dshell/cluster/run.sh \
      examples/dshell/cantilever.json examples/dshell/l_bracket.json examples/dshell/mbb.json \
      --set output_dir=$PWD/runs_dshell/LWR_P5
    # uniform comparator: same with --set search.mode=uniform output_dir=$PWD/runs_dshell/LWR_P5_uniform (budget 8)
    # single run directory: python -m dshell run <cfg> --out <run_dir> [--set ...]

## Open issues

1. **Relative mode with m = 0.02 asks every hollow design to beat the solid by 2 % in c and lambda1.** Designs near the
   solid (large k) cannot (MBB k = 27: c/c* 0.9999, G = ln 1.02 stuck), so savings come only from outward-offset
   designs with low k; the Cantilever and MBB screens (budget 4) predicted no feasible k. Expect small savings or
   stay-solid outcomes in P5; whether m applies in relative mode is a plan decision.
2. LOBPCG warm starts from the solid's modes do not save iterations on hollow designs (52-104 iterations, the 0.4 mm
   design check took longer than the cold solid); scipy's block tolerance also waits for all 6 vectors. A follow-up
   could stop on mode 1 only (custom loop) or drop warm starts.
3. The marching-cubes final mesh is not watertight (L-bracket: 52 bodies incl. sealed-void surfaces) and the STEP is a
   faceted shell, not a solid, and large (860 MB at 164k faces). STEP reload was being checked by job 9385238.
4. Old dshell is not bit-reproducible run to run (pyamg setup); the guard uses rtol 1e-6.
5. Not tested on x86_64 or Windows (no Slurm-specific code in the package; `resource` is optional).

## Segmentation thresholds (A3)

`segmentation.joint_k` = 1.6 (joint ball radius / local radius: the joint/strut split) and
`segmentation.min_region_fraction` = 0.002 (regions below this share of the volume merge into neighbours; was
hard-coded, now a key). Sensitivity: 0.8 / 3.2 and 0.001 / 0.004.

## Next

- Coordinator: launch P5 with the command above (3 slots, 32 GB, 4 h) and the uniform comparator; decide issue 1.
- P4: compare the table above with cshell's c0, lambda1_0 at 0.4 mm (same parts).
- Optional: faster eigen-solves (issue 2); watertight export (issue 3).

## Per-region walls (PLAN §13 C1-C4, branch `study/lwr-dshell-walls`)

`search.walls = "per_region"` (default) | `"shared"`; lightweight mode uses smooth ramp cells (`fe.cell_fill`), constant_mass
keeps the sub-cell mean. Exact gradients in `dshell/sensitivity.py`, SLSQP from an OC start in `lightweight.py`
(`optimise_walls`); tests `tests/dshell/test_walls.py`. Run table `docs/lightweighting/runs_dshell_walls.csv` (rw_* x 18 +
rw_sharedwall x 3) -> `runs_dshell/LWR/<name>/<Part>/`.

Output keys (for the report):
- `regions.csv`: column `wall_mm` (wall of the best candidate for its hollow regions; the shared s in shared mode; empty
  for solid regions); existing `best_candidate`/`final` columns unchanged.
- `run_info.json` `lightweight.selected`: `walls` ({"<region id>": mm} or null in shared mode), `wall_min`, `wall_median`,
  `wall_max`, plus the old keys (`s` = median wall in per-region mode); `lightweight.walls` = {`mode`, `budget_per_k`,
  `per_k`: [{k, n_hollow, s_start, s_oc{min,median,max}, scaled{alpha,V_ratio,G,feasible}, slsqp{status,message,nit},
  evaluations, best{V_ratio,saving,c_ratio,lam_ratio,wall_min,wall_median,wall_max}}]};
  `lightweight.reference.lambda_Y`, `.lambda_S`; `lightweight.selected_lambda_Y_S`; `decision.best_walls`; `best.walls`.
- `summary.json`: `mass` = {solid_g, final_g, density_g_cm3, solid_source, final_source, solid_reference_check
  {reference_g, relative_error, tolerance 0.01, status pass/FAIL}}; `lightweight result` adds `wall mode`,
  `walls per region mm`, `walls min / median / max mm`, `hollow regions`, `per-k wall optimisation`;
  `strength (reported only, not a constraint)` adds `solid lambda_Y = sigma_y/sigma_bar`, `solid lambda_S =
  sigma_UTS/sigma_bar` (and `final ...`/`best candidate ...` equivalents); same in summary.txt.
- `evaluations.csv` rows: `walls`, `wall_min`, `wall_median`, `wall_max`, `aggregate`, `t_grad`; stages `walls_start`,
  `walls_oc`, `walls`, `check_opt`.
- `history.csv` per-region rows add `n_hollow`, `s_min`, `s_median`, `s_max`, `walls` ("id:mm;..."), `lam_aggregate`,
  `adjoint_iterations`, `t_grad_s`.
- Report page `plots/11a_walls_per_region.png` (regions coloured by wall + bar chart).

Verification (coarse L-bracket, SDF 0.8 / FE 1.6 mm, k = 0, 15 hollow regions, random walls 1.5-2.5 mm; central FD at
steps 1e-2/1e-3/1e-4 mm, best step per region; job 9395694, `tests/dshell/test_walls.py`):
- sum_r w_r = 1 - theta to 1.2e-7; equal walls reproduce the shared design's volume.
- dV/ds_r: worst 1.1e-4; d ln c/ds_r: worst 1.1e-4; d ln lambda1/ds_r (exact, incl. the adjoint K_sigma(u) term),
  top-3 regions by |gradient| (0.50, 0.051, 0.0055): 6.3e-5, 1.1e-6, 2.8e-6; p-norm aggregate (forced, 6 modes, ARPACK
  reference eigen-solve): worst 7.2e-5. Components ~1e-4 of the largest are not resolvable by FD (noise floor).
- FD at 1e-2 mm is limited by cells crossing vf_min / the K_sigma mask (cell count changes), i.e. kinks, not the gradient.
- AMG-PCG cannot reach fe.tol = 1e-12 (stalls at 800 iterations); the adjoint uses fe.tol (1e-8 in production).
- Tiny runs (coarse L-bracket, budgets 6/8): per_region accepted, 2.45 % (SLSQP converged in 4 iterations, 8 FE evals),
  shared runs end to end. Full L-bracket constant_mass guard vs pre-change golden: IDENTICAL (job 9397175, a123e57); suite 23/23 passed incl. the B3 guard (job 9397174). Matrix: array 9397173 @ a123e57.
