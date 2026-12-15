# cshell — continuous shelling optimiser (lightweighting by default)

**Default (`objective.type = "lightweight"`, `docs/lightweighting/PLAN.md`, 2026-12-14):** `cshell` turns a solid part
(STEP) into the **lightest** hollowed, variable-thickness shell part that meets a compliance and a buckling requirement:

    minimise V/V0   subject to   c/c* ≤ 1/(1 + m),  λ1/λ* ≥ 1 + m      (requirements.margin m = 0.02)

as MMA constraints, with no mass restoration (V is free) and **no strength constraint** (the stress is reported as the
yield factor σ_y/σ̄ and strength factor σ_UTS/σ̄, σ̄ the 0.995 von Mises quantile). c = fᵀu; λ1 is the lowest positive
linear buckling factor (raw, no knock-down), constrained through the 6-mode p-norm μ̃ scaled by γ = μ1/μ̃ of the previous
iterate (held fixed in the gradient, so the constraint tends to λ1 itself). By default c\* and λ\* are **relative**: the
solid analysed by the same pipeline on the same grid (each grid has its own reference); `requirements.c_star_Nmm` and
`requirements.lambda_star` set absolute values. The design is accepted iff c ≤ c\* and λ1 ≥ λ\* (margin 0) on the
optimisation and the ½h_e-shifted grid, it saves mass (J = 1 − V/V0 > 0) and the export passed; otherwise the solid is
kept with the reason. The P-based lightweight mode of PLAN_lightweight (K/K0, P/P0 ≥ 1.02; results in
`examples/cshell/runs_lightweight/`) was replaced by this one.

**DfAM features are off by default** (Chapter 8 switches them on): no escape holes, as-built wall bias 0, no keep-outs,
v_min only what the numerics need (0.8 mm = 2 elements of the 0.4 mm grid; voids < 0.5 mm³ filled). The minimum wall
`manufacturing.t_min_mm` = **1.2 mm is a resolution floor**: 3 elements of the finest analysis grid (h_e 0.4 mm), the
fewest for which a q1_im wall resolves bending and local shell buckling; it is not the 1.5 mm MJF printability limit.
Previous (printability) values: `t_min_mm` 1.5, `wall_bias_mm` 0.2, `void_min_mm` 3.0, `void_min_mm3` 30,
`export.escape_holes` true (2 holes of 3 mm per void).

**Constant mass (`--set objective.type=weighted`, the previous default, unchanged):** a hollowed shell part of the
**same mass** that is stiffer and/or stronger. One run starts from the original solid and maximises the weighted objective

    J = w_K ln K/K0 + w_P ln P/P0        (w_K = w_P = 0.5)

(K stiffness, P capacity = soft-min of strength p-norm and global linear buckling, both relative to the solid),
subject to constant mass, floors K/K0 ≥ 0.85 and P/P0 ≥ 0.85, minimum wall t_min, minimum void v_min and as-built
biases. Spec: `docs/cshell/THEORY_continuous.md`; plan as implemented: `docs/cshell/plans/PLAN_single_run.md`; validation:
`docs/cshell/VALIDATION.md`; costs: `docs/cshell/BENCHMARKS.md`; state and known issues: `docs/cshell/STATUS.md`.

## Use (Isambard-AI; nothing on the login node)

1. Config: copy `examples/cshell/cantilever.json` — `name`, `step_file`, `output_dir`, `supports` (face selectors),
   `loads` (face selectors + `force_N`). Everything else defaults (`cshell/config.py`); override with `--set k=v`.
   `python -m cshell init` / `faces` print a template and the STEP faces (run via `gpu_test.sh`).
2. Run one part (one Slurm job, one GPU, auto-resumed across 24 h allocations; optimise then finalise in the same job):

       cshell/cluster/launch_part.sh examples/cshell/<part>.json [--set k=v ...]

   Same thing without the wrapper: `sbatch cshell/cluster/run.sh <cfg> [run args]`; CLI `python -m cshell run <cfg>
   [--resume DIR] [--max-hours H] [--no-finalise]`.
3. Re-run finalise on a finished run (shifted-grid re-score, 0.2 mm GPU export, summary, report; the run directory is
   left untouched with `--out`): `sbatch cshell/cluster/export.sh <run_dir> [--out DIR] [--h MM] [--sensitivity]`
   (CLI `python -m cshell export <run_dir>`). A report alone: `python -m cshell report <run_dir>` in a GPU job.
   Buckling modes alone (GPU): `python -m cshell modes <run_dir> [--n 3] [--eig-tol 1e-4]` writes `modes.npz` /
   `modes.json` (λ1..λn of the solid and the final design on the optimisation grid, surface-point mode shapes, tags
   global/local/BC with their energy shares, and a check that λ1 matches summary.json to 1e-3; exit 4 if not).
   Finalise runs it for lightweight runs. Regenerate modes + report of many finished runs (one GPU array task per run
   directory, idempotent): `bash cshell/cluster/regen_modes.sh <runs_root> [throttle]`.
4. Results in `<output_dir>/<name>/`: `summary.txt` / `summary.json` (decision, J, K/K0, P/P0, governing mode, mass
   check, export checks), `final_design.stl` (multi-shell: sealed voids are separate shells), `final_design_export.json`,
   `wall_thickness.csv`, `fields.vtp` (ParaView), `report.pdf` + `plots/`, `history.csv`, `xi_solid_phase*.npy`,
   `design_solid_phase*.npz`, `finalise_log.txt`, `modes.npz` / `modes.json` (lightweight runs).
   Mode tag (same definition as the dshell report): with U_e = ½ φ_eᵀK_eφ_e, E_v = share of ΣU_e within 3·t_min of an
   interior void (elements with ρ0 − ρ > 0.5) and V_v = ρ-weighted material share there; **local** iff E_v > 0.5 and
   E_v ≥ 1.5·V_v, else **global** (a thin-walled shell has V_v ≈ 1); **BC** in addition if > 50 %
   lies within `capacity.exclude_bc_mm` of a clamped node. The solid has no interior void: its modes are global.

Committed results for the three example parts (reports, summaries, fields, preview STLs):
`examples/cshell/runs/<part>/`, described in `examples/cshell/runs/README.md`.

## Key config keys

| Key | Default | Meaning |
| --- | --- | --- |
| `objective.type` | `"lightweight"` | `"lightweight"`: min V/V0 s.t. c ≤ c\*/(1+m), λ1 ≥ (1+m)λ\* (above); `"weighted"`: J = ½ ln K/K0 + ½ ln P/P0 at constant mass with floors as MMA constraints; `"compliance"`: J = ln K/K0 with `objective.constraints` (`buckling`, `strength`) |
| `requirements.margin` | 0.02 | Optimiser margin m (absorbs the optimisation vs shifted-grid difference); acceptance uses m = 0 |
| `requirements.c_star_Nmm`, `lambda_star` | `null`, `null` | Absolute c\* (N·mm) and λ\*; `null` = relative to the solid on the same grid |
| `requirements.lambda1_damping` | 0.5 | Geometric damping of the γ = μ1/μ̃ update |
| `material.yield_MPa`, `uts_MPa` | 36.6, 48.3 | PA11; reported yield and strength factors only |
| `manufacturing.t_min_mm`, `wall_bias_mm`, `void_min_mm`, `void_min_mm3` | 1.2, 0, 0.8, 0.5 | Resolution floor and numerics (see above; printability values 1.5, 0.2, 3.0, 30) |
| `objective.w_stiffness`, `w_capacity` | 0.5, 0.5 | Weights w_K, w_P (weighted) |
| `objective.floor_stiffness`, `floor_capacity` | 0.85, 0.85 | K/K0 and P/P0 floors |
| `objective.feasibility_tol` | 0.01 | Acceptance: every floor ratio may fall short of its floor by this fraction (1 %) |
| `objective.floor_strength`, `floor_buckling` | `null`, `null` | Optional per-mode floors relative to the solid: σ_PN0/σ_PN ≥ f_S, λ_B/λ_B0 ≥ f_B (P/P0 alone binds only the governing mode); set e.g. `--set objective.floor_strength=1.0` |
| `optimiser.starts` | `["solid"]` | Start designs (`uniform`, `dshell`, `neutral` remain available) |
| `growth.enabled`, `growth.quantiles`, `growth.patience` | on, 0.1…1.0, `None` | The hollow-allowed region grows in order of the shear/flexure ratio R through every quantile (patience `None`: all quantiles run) |
| `design.closure_skirt_mm` | 1.5 | Closure spreads over this skirt at closure borders (0 = off) |
| `design.taper_mm` | `null` | Solid-to-hollow taper length (mm): `null` = the phase filter radius r_f (with `design.taper` true, the default), `0` = hard step (= `design.taper` false), L > 0 = L mm independent of r_f (ablation, docs/lightweighting/PLAN.md §11 A2) |
| `design.uniform_wall` | `false` | Ablation: two scalars over all hollow regions, a uniform outward offset d_u (d = min(d_u, d^hi)) and inner offset a_u, so the wall w = d_u + a_u is uniform where d is not clearance-limited (a_u = 0 is dshell's uniform shell); filter bypassed, MMA on the 2 variables, the growth schedule still picks the hollow-allowed set. Solid start and `lightweight` only; d_u ≤ `design.outward_extent_initial_mm` (no outward-extent extension). Logged as `wall_d`, `wall_a`, `wall_w` in `history.csv`, the design npz and `summary.json` `opt.uniform_wall` (THEORY §3.11) |
| `export.h_mm` | 0.2 | GPU streaming export resolution |
| `export.escape_holes` | `false` | Escape (powder-removal) holes are optional; off: enclosed voids stay sealed |

## What runs

- Optimiser (`cshell/optimise.py`): MMA on per-vertex thickness/offset fields (smoothed with an F² filter, smoothed
  r_MA, taper, closure skirt), geometry chain ψ → χ → ρ on the GPU (Warp), growth of the hollow-allowed region,
  continuation phases A (h_e 0.8 mm) → B (0.4 mm).
- FE (`cshell/fe_twogrid.py`, default `fe.engine = "twogrid"`): active-set q1_im hexes, matrix-free fine operator,
  Galerkin coarse level factorised by cuDSS, Chebyshev–Jacobi, fp64 PCG; buckling by block-Krylov; one GPU.
  `fe.engine = "direct"` (cuDSS fp64) is kept for validation. Runs differ at ~10⁻⁴–10⁻³ in final J (GPU atomic sums).
- Finalise (`cshell/finalise.py`, called by `run`/`export`): re-score on a ½h_e-shifted grid, streaming 0.2 mm GPU
  export (`cshell/export.py`) with mass correction, summary, report (`cshell/report.py`). There is no collect stage.
  The legacy multi-start `cshell collect` remains for Stage 2 run directories.

## Costs (GH200)
A full part is one GPU job: round-4 validation (`runs_cshell/SR_VAL4`) used ≤ 36 GiB GPU and ≤ 5.5 GiB host for
finalise (re-score 155–215 s, export 19–36 s). Per-iteration costs: `docs/cshell/BENCHMARKS.md`.

## Known limits
See `docs/cshell/STATUS.md`: residual export fins (54–126 mm³, ≈ 0.1 % V); body-fitted validation not run at
production scale (needs a scalable solver); the export mass residual is absorbed by the mass correction.
