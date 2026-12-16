# INDEX: map of the repository

Constant-mass structural shelling: a solid part becomes a hollow shell part of the same mass that is stiffer and/or
stronger. Three optimisers, from simplest to most general:

| Optimiser | Code | Design variables | Docs | Example results |
| --- | --- | --- | --- | --- |
| **ushell** (uniform shell) | `ushell/` (Fusion 360 add-in) | one wall thickness | `README.md` (install) | `ushell/logs/` (example log) |
| **dshell** (discrete regions; was `vshell`) | `dshell/` | which regions are hollow + their wall | `dshell/README.md` | `examples/dshell/runs/<part>/` |
| **cshell** (continuous) | `cshell/` | per-vertex wall thickness and offset fields | `cshell/README.md`, `docs/cshell/` | `examples/cshell/runs/<part>/`; escape holes + floors 1.00: `examples/cshell/runs_escape_floor1/<part>/`; lightweighting study: [`docs/cshell/reports/lightweight_study.html`](docs/cshell/reports/lightweight_study.html) |

Renamed 2026-10-31: `vshell` → `dshell`, `continuous/` → `docs/cshell/`, `shell_lightweighting/` → `ushell/`,
`examples/step/` → `examples/parts/`, `examples/runs/` → `examples/dshell/runs/`. Older documents keep the old
names in their text.

## Top level

| Path | Contents |
| --- | --- |
| `README.md` | Overview, licence disclaimer, how to install the Fusion add-in |
| `INDEX.md` | This map |
| `LICENSE` | Licence |
| `ushell/` | Fusion 360 add-in: `ShellOptimisation.py`, `ShellOptimisation.manifest` (Fusion keys on these names), `resources/`, `logs/` |
| `dshell/` | Discrete-region optimiser (Python package): `README.md`, `requirements.txt`, `cli.py`, `config.py`, `geometry.py` (STEP, tessellation), `segment.py`, `field.py`, `fe.py` (voxel FE), `mechanics.py`, `optimise.py`, `lightweight.py` (default lightweight search), `buckling.py` (global linear buckling), `report.py`, `util.py`, `cluster/` (Slurm wrappers) |
| `cshell/` | Continuous optimiser (Python package): `README.md`, `cluster/` (Slurm scripts), `cli.py`, `config.py`, `surface.py`, `band.py`, `design.py`, `objective.py`, `fe_twogrid.py` / `fe_sparse.py` / `fea.py` (FE), `mma.py`, `optimise.py`, `finalise.py`, `export.py`, `validate.py` / `bodyfit_gpu.py`, `report.py` (`collect.py`: legacy Stage 2) |
| `examples/parts/` | The three Study 1 STEP parts: `Solid MBB.step`, `Solid Cantilever.step`, `Solid L-bracket.step` (shared by all optimisers) |
| `examples/dshell/` | dshell configs (`mbb.json`, `cantilever.json`, `l_bracket.json`) and `runs/<part>/` results |
| `examples/cshell/` | cshell configs (`mbb.json`, `cantilever.json`, `l_bracket.json`), `bench/` (B1–B3 benchmark parts + configs, `make_bench.py`), `runs/<part>/` results, `runs_escape_floor1/<part>/` (escape holes, all floors 1.00) |
| `docs/cshell/` | cshell theory, status, validation, benchmarks, plans, research notes and Owen's reference FE code (details below) |
| `feasibility/` | Feasibility prototype for variable thickness (scripts, results JSON, figures; `feasibility/README.md`) |
| `tests/dshell/` | dshell tests (`test_basic.py`, `test_buckling.py`, `test_lightweight.py`, `compare_runs.py`, `golden/` configs; scripts `validate_tubes.py`, `validate_thin_wall.py`) |
| `tests/cshell/` | cshell pytest suite (CPU by default, `@pytest.mark.gpu` tests need CUDA) |

## Results and reports, per optimiser and part

| Part | dshell (`examples/dshell/runs/`) | cshell (`examples/cshell/runs/`) |
| --- | --- | --- |
| MBB | `MBB/report.pdf`, `summary.txt`: solid kept (J +0.0003) | `MBB/report.pdf`, `summary.txt`: accepted, J +0.496, K/K0 1.113, P/P0 2.42 (buckling) |
| Cantilever | `Cantilever/report.pdf`: hollow design accepted (J +0.479) | `Cantilever/report.pdf`: accepted, J +0.478, K/K0 0.975, P/P0 2.67 (buckling) |
| L-bracket | `L-bracket/report.pdf`: solid kept | `L-bracket/report.pdf`: accepted, J +0.069, K/K0 1.091, P/P0 1.05 (strength) |

- **dshell runs** (`examples/dshell/runs/<part>/`, from before the rename, so the texts say `vshell`): `report.pdf`,
  `summary.json/.txt`, `run_log.txt`, `run_info.json`, `config_used.json`, `regions.csv`, `evaluations.csv`,
  `mass_sweep.csv`, `escape_holes.csv`, `sensitivity.csv`, `arrays.npz` (segmentation; the cshell `dshell` start reads
  it). No STLs. 2–3 MB per part.
- **cshell runs** (`examples/cshell/runs/<part>/`, round-4 single-run results): report, summaries, history, fields
  (`fields.vtp` for ParaView), `xi_solid_phase*.npy` / `design_solid_phase*.npz`, plots, and decimated preview STLs
  (`final_design_preview.stl`, `original_preview.stl`). File list, the full-resolution data location on Isambard and
  how to regenerate: `examples/cshell/runs/README.md`. J = 0.5 ln K/K0 + 0.5 ln P/P0 at constant mass, re-scored on
  the exported design; results and known issues in `docs/cshell/STATUS.md` §5 (Stage 2 comparison:
  `docs/cshell/VALIDATION.md` V6).

### Reports (HTML, `docs/cshell/reports/`)

| Report | Topic |
| --- | --- |
| [`lightweight_requirements.html`](docs/cshell/reports/lightweight_requirements.html) | Lightweighting at the thesis requirements (c ≤ c*, λ1 ≥ λ*): solid vs uniform shell vs dshell vs cshell on the three parts, sensitivities, ablations, modes, 3D views. Built by `docs/lightweighting/scripts/build_report.py` (rebuild: `sbatch docs/lightweighting/scripts/report_job.sh`); code on branch `study/lightweight-requirements`, on main |
| [`report.html`](docs/lightweighting/abaqus/report.html) | Abaqus re-analysis of the lightweighted designs with the thesis supports: c, λ1, support bounds, Riks capacity. Built by `docs/lightweighting/abaqus/scripts/report.py`; on branch `study/abaqus-reanalysis` |
| [`lightweight_study.html`](docs/cshell/reports/lightweight_study.html) | Earlier cshell lightweighting study (P-based, PR #4, now merged): K/K0, P/P0 ≥ 1; savings 2.4–14.9 % on the three parts, 30–50 % on stocky demo parts |

## How to run

- **ushell**: install in Fusion 360 (see `README.md`), run from Utilities → Add-Ins.
- **dshell** (any PC): `pip install -r dshell/requirements.txt`, then from the repository root
  `python -m dshell run examples/dshell/l_bracket.json` (details `dshell/README.md`).
- **cshell** (Isambard-AI, one GH200 per part; never on the login node): environment in `cshell/cluster/env.sh`
  (conda env from `docs/cshell/environment.yml`); full part:
  `cshell/cluster/launch_part.sh examples/cshell/cantilever.json` (one run from the solid, finalise in the same job);
  `python -m cshell --help` for `setup`, `run`, `export`, `report`, `faces`, `init`. Outputs go to
  `runs_cshell/<name>/` (a symlink at the repository root to project storage; configs' `output_dir`). Details:
  `cshell/README.md`, `cshell/cluster/README.md`.

## Tests

- dshell: `python tests/dshell/test_basic.py` (~1 min), `tests/dshell/validate_tubes.py`, `tests/dshell/validate_thin_wall.py`.
- cshell: `sbatch cshell/cluster/cpu_test.sh` (CPU) and `sbatch cshell/cluster/gpu_test.sh pytest tests/cshell` (GPU).

## Documents (`docs/cshell/`)

| File | Contents |
| --- | --- |
| `THEORY_continuous.md` | cshell specification: geometry, mechanics, sensitivities, optimiser, export, validation, outputs |
| `STATUS.md` | Log, plan, risks, per-part results (§5) |
| `VALIDATION.md` | Validation record V1–V7 (V6: the three parts vs solid / uniform shell / dshell / manuscript) |
| `BENCHMARKS.md` | Costs and timings |
| `HANDOVER.md` | Hand-over at the end of Stage 2, Stage 3 candidates |
| `OPEN_QUESTIONS.md` | Questions and decisions |
| `PROMPT_*.md`, `README.md` | Session prompts and the hand-over pack description |
| `plans/` | Agreed plans per work package (`PLAN_*.md`, incl. this restructure) |
| `reports/` | Self-contained HTML study reports: [`lightweight_study.html`](reports/lightweight_study.html) (cshell as a lightweighter: min mass s.t. K/K0, P/P0 ≥ 1; code on draft PR #4, branch `worktree-cshell-lightweight`) |
| `research/` | Studies behind the decisions (scripts, job logs, `REPORT.md` per study) |
| `reference/` | Owen's FE stack used by cshell (`analysis.py`, `gpu_analysis.py`), `baseline_optimiser.py`, manuscript `main.pdf`, exports of the vshell theory doc and the feasibility study |
| `environment.yml` | cshell conda environment (aarch64) |
