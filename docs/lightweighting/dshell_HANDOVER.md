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

## Results

See the sections below (filled as jobs finish).
