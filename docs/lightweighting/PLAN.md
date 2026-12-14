# PLAN: lightweighting at the thesis requirements (dshell + cshell)

**Status:** approved 2026-12-14 (Owen) · **Branch:** `study/lightweight-requirements` from `origin/worktree-cshell-lightweight` @ `047a512` (draft PR #4 is not merged; `main` is never pushed to) · **Machine:** Isambard-AI (`isambard-ai` skill, `check_env.sh` OK on login41)
**Autonomy:** full after approval (stop only on the study-protocol stop conditions and §8) · **Priority:** time to completion
**Brief:** `docs/PROMPT_isambard_lightweighting.md` · Study docs: `docs/lightweighting/` (this file, `STATUS.md`, report)

## 0. Facts the plan rests on

| Fact | Where | Consequence |
|---|---|---|
| dshell's deps (build123d 0.13, cadquery-ocp 8.0.1.1, skan, pyamg, libigl, trimesh) are already in the aarch64 cshell conda env | `envs/cshell` (pip list, 2026-12-14) | No new env or container. dshell jobs source `cshell/cluster/env.sh`. Still to confirm: `test_basic.py` passes there (P0). |
| dshell FE: voxel hex8 with incompatible modes, h_FE = `sdf_mm`·`fe_factor` = 0.8 mm; scipy CSR; pyamg-SA-preconditioned CG with rigid-body near-null space; clamps by removing DOFs; centre stresses per cell | `dshell/fe.py:72,140-219` | Kg can reuse the chunked CSR assembly and centre stresses. Free-DOF masking is duplicated in `optimise._solve_multi`, so factor it out once. |
| dshell design: the first k regions of the R-ranked list (plus mounts) are solid and the rest hollow, with one common wall s. Constant mass comes from `brentq` on s (`field.solve_offset_active`). `mass_sweep.csv` is geometry only. There is 1 FE solve per candidate and a budget of 10. | `dshell/optimise.py:104-146,258-353`, `field.py:85,96-105` | Lightweight mode keeps the family (k) and frees s, so the mass is V(k, s) from geometry. |
| dshell capacity: λ = min(λ_s strength quantile, λ_E Euler struts with K_eff, λ_L local plate/cylinder). No eigen-analysis. | `dshell/mechanics.py:84-183` | Add a global λ₁. The heuristics stay as diagnostics only. |
| cshell lightweight (branch): min V/V₀ s.t. ln K/K₀ ≥ ln 1.02 and ln P/P₀ ≥ ln 1.02. MMA with f₀ in constraint units. Mass restoration is off. Acceptance is K/K₀ ≥ 1 and P/P₀ ≥ 1 on the optimisation and ½h_e-shifted grids, plus J > 0 and a mass-matched watertight export. It is already the default type. | `cshell/optimise.py:356-368,454-460,681,1069-1100`, `finalise.py:181-196`, `config.py:58-68` | The structure stays. P is swapped for λ₁, and c\*/λ\* can be absolute. |
| cshell buckling: block Krylov, 6 modes kept, positive modes only, p-norm μ̃ = (Σμⱼ⁸)^{1/8} ≥ μ₁ with one adjoint. The per-mode dμⱼ is computed but not returned. Kσ is excluded within 2 mm of clamps. Knock-down κ_b = 0.85. | `cshell/fe_sparse.py:540-625`, THEORY §4.4(c) | A plain μ̃ constraint is conservative by up to 6^{1/8} = 1.25 on λ₁ when the modes cluster. See D3. |
| cshell grids: phase A h_e 0.8 mm, phase B 0.4 mm (finest analysis grid). Export at 0.2 mm. | `cshell/config.py:39` | A 2–3 element resolution floor is 0.8–1.2 mm. |
| Branch results (P-based): mass saving Cantilever 2.4 %, L-bracket 3.9 %, MBB 14.9 %. 29–38 min per part on one GH200, ≤ 25.5 GiB GPU, ≤ 5.7 GiB host. | `examples/cshell/runs_lightweight/` | Sizes the cshell jobs (~1 h request). |
| dshell cost (x86 desktop, 0.8 mm FE): 15–23 min per part, 10 solves of 30–70 s at 0.3–0.65 M DOF, 2.4–4.5 GB | `dshell/README.md` | A 0.4 mm FE grid would have ~8× the DOF (2.5–5 M). Its cost is measured in P0 before it is used (D2). |

## 1. Goal and questions

Make dshell and cshell solve the same Chapter 5 problem with the same defaults:

> min mass s.t. c ≤ c\*, λ₁ ≥ λ\*, with mounts preserved, the stay-solid rule, and no strength constraint (stress is reported only).

Then run both on the three solid Fusion parts.

- Q1: How much mass does each tool save at c ≤ c₀ and λ₁ ≥ λ₁,₀? H: cshell ≥ dshell on every part, because it has more design freedom.
- Q2: Does dropping the strength constraint and the DfAM limits change the savings of the P-based branch (2.4 / 3.9 / 14.9 %)? H: L-bracket gains most, because it was strength-governed.
- Q3: Do the tools' solid c₀ and λ₁,₀ agree with each other (both voxel q1_im, same clamps)? H: within 5 % at matched resolution. The Abaqus values differ by BC; this is explained, not tuned.

## 2. Requirements

| # | Requirement | Consequence |
|---|---|---|
| R1 | Both tools: constraints c/c\* ≤ 1/(1+m) and λ₁/λ\* ≥ 1+m, with m = 0.02 (`requirements.margin`) | Shared config block `requirements` in both `config.py` |
| R2 | c\*, λ\* default **relative**: the tool's own analysis of the starting solid on the same grid. Absolute `requirements.c_star_Nmm` and `requirements.lambda_star` are also accepted. `summary.json` and the report record which was used and the values. | For relative mode, each grid (phase A/B, shifted, check) uses its own solid reference. Absolute values are fixed. |
| R3 | Acceptance: c ≤ c\* and λ₁ ≥ λ\* with m = 0 on both grids, plus a positive mass saving (cshell also needs a mass-matched watertight export). Otherwise the solid is returned with the reason. | The existing `decide()` (cshell) and decision block (dshell) are rewritten for this. |
| R4 | No strength constraint. Report the yield factor σ_y/σ̄ and strength factor σ_UTS/σ̄. | σ̄ = the calibrated stress measure (cshell p-norm; dshell 0.995 quantile). New material keys (D5). |
| R5 | dshell: `objective.type = "lightweight"` is the default. `"constant_mass"` is unchanged. | Regression guard: bit-exact on a fixed tiny case |
| R6 | dshell global linear buckling λ₁. Verified on an Euler column, a plate, and cshell's λ₁ on the solids. | New `dshell/buckling.py` |
| R7 | cshell: P is replaced by λ₁ in lightweight mode. The `"weighted"` mode still works. | Regression guard on a weighted tiny case |
| R8 | DfAM off by default in both tools: no escape holes, wall bias 0, no keep-outs, no MJF v_min beyond numerics. The minimum wall becomes a resolution floor. Every feature stays behind its key, with its old value documented. | `config.py` ×2, READMEs, THEORY/STATUS |
| R9 | Start from `examples/parts/Solid {Cantilever,L-bracket,MBB}.step` with their existing load/support configs (P₀ = 200 N) | Configs unchanged except where overrides are needed |
| R10 | Code is machine-independent: resources detected at run time, paths from config/CLI/env, still runs on x86_64. Slurm stays only in thin wrappers. | New `dshell/cluster/` wrappers, beside `cshell/cluster/` |
| R11 | Export the final designs as STL and STEP | D7 |

**Out of scope:** the Abaqus re-analysis; DfAM studies (Chapter 8); multi-load cases; merging PR #4.

## 3. Method

### 3.1 Shared definitions
- c = fᵀu (N·mm). λ₁ = the lowest positive eigenvalue of (K + λ K_σ(u)) φ = 0, in both tools with **κ_b = 1** in the constraint (D4). K_σ is built from the linear stress state of the same load case. K_σ is excluded within `exclude_bc_mm` = 2 mm of clamped nodes and in cells with fill below 0.1. This is cshell's existing rule, applied in dshell too, so both tools solve the same model (D8).
- g_c = ln(c/c\*) + ln(1+m) ≤ 0 and g_λ = ln(1+m) − ln(λ₁/λ\*) ≤ 0. The objective is V/V₀ (mass ∝ volume, one material).
- Resolution floor (minimum wall) t_floor = 3 × 0.4 mm = **1.2 mm** in both tools (D1). Minimum void v_min = 2 × h_e,fine = 0.8 mm (numerics only: the cshell sliver penalty and export opening, and dshell void clean-up). Sealed voids smaller than 2 cells, (0.8 mm)³, are filled.

### 3.2 dshell buckling (`dshell/buckling.py`)
- **K_σ:** per cell, K_σ,e = Σ_gp Gᵀ (σ_e ⊗ I₃) G |J| w, with 2×2×2 Gauss on the compatible trilinear shape functions, σ_e the homogenised centre stress (material stress × fill), and no incompatible-mode contribution. Assembled with the same chunked CSR path as `fe.assemble`, on free DOFs only.
- **Eigenproblem:** largest μ = 1/λ of (−K_σ) φ = μ K φ by **LOBPCG** (scipy), with B = K (SPD), the pyamg SA hierarchy from the static solve as preconditioner, a block of 6, tol 10⁻⁶, and warm start from the solid's modes. λ₁ = 1/μ_max over μ > 0. A non-converged result is logged and retried with a bigger block and more iterations. It is never accepted silently. For small test problems, shift-invert `eigsh` with a sparse LU is the reference.
- **Mode check:** report the modal strain-energy share in struts, joints and mounts, and flag modes with more than 50 % energy within 2 mm of a BC.
- **Verification:**
  - a clamped-free Euler column, P_cr = π²EI/4L², at 3 resolutions, error ≤ 3 % at the finest and decreasing;
  - a simply supported square plate in uniaxial compression (k = 4, BCs on DOF sets in the test, b/t = 20, 3–4 elements through t), ≤ 5 %;
  - λ₁,₀ of the three solids against cshell's λ₁ (κ_b = 1) at 0.4 mm, target ≤ 5 %; any gap is explained by the element and BC-node differences.

### 3.3 dshell lightweight search (`objective.type = "lightweight"`)
Design = (k, s): k is the number of R-ranked regions kept solid (k = 0 is a mounts-solid uniform shell), and s ≥ t_floor is the common wall. V(k, s) is geometry only (milliseconds, the `mass_sweep` machinery), decreasing in s and increasing in k.
1. **Reference:** FE plus buckling of the solid gives c₀ and λ₁,₀ (or the absolute c\*, λ\*). 1 evaluation.
2. **Screen:** n_screen (default 4) k values spaced over the feasible family, always including k = 0. Each is evaluated at s_lo = t_floor and s_hi (the wall giving 50 % of the solid's hollowable mass saving, from geometry). Fitting ln c and ln λ₁ linearly in ln s gives a predicted s\*(k) and V\*(k). 8 evaluations.
3. **Refine:** for the 2 k values with the lowest predicted V\*, run a safeguarded secant/bisection on s for the binding constraint until the bracket is ≤ 0.05 mm or the mass gap is ≤ 0.2 % of V₀. About 4 evaluations each.
4. **Check:** re-analyse the best feasible design and the solid on the check grid (D2) with m = 0. If it fails, step s up within the bracket and re-check, up to 2 times. Then apply the stay-solid rule.

Budget `search.max_fe_evaluations` = 20, and each evaluation is one static solve plus one buckling solve. `search.n_screen` and `search.n_refine` are config keys, and the budget is logged per stage. The k = 0 branch is also the **uniform-shell reference** at the same requirements, reported even when it does not win. One common wall is kept (per-class walls are listed as future work).

### 3.4 cshell retarget
- Lightweight constraints become `floor_K` (as now, with c\* relative or absolute) and a new `floor_L` on λ₁. `floor_P` and the strength terms leave the lightweight constraint set; `sig_ratio` and the factors stay reported.
- **λ₁ constraint (D3):** p-norm aggregate with **adaptive normalisation**: λ̂₁ = 1/(γ μ̃), where γ = μ_max/μ̃ is taken from the previous iterate and held fixed in the gradient, as in the stress normalisation (THEORY §4.4(b)). λ̂₁ → λ₁ as the design settles. Acceptance always uses the exact λ₁. dμ̃ already exists, so no new adjoint is needed.
- `"weighted"` and `"compliance"` modes are unchanged, guarded by a bit-exact tiny run.
- DfAM defaults: wall_bias 0, outer_bias 0 (already 0), keep_out [] (already), escape holes off (already), t_min 1.5 → 1.2, void_min 3.0 → 0.8 mm, void_min_mm3 30 → 0.5 mm³ (≈ 2³ cells at 0.4 mm). Closure skirt and taper are smoothing numerics and are kept.

### 3.5 Tests
- **dshell:**
  - buckling: Euler, plate, an eigen-residual check, and symmetry of K_σ;
  - K_σ against a finite difference of the tangent stiffness on 2 cells;
  - lightweight tiny case (a 30 mm tube cantilever, 0.8 mm FE, under 5 min);
  - `constant_mass` bit-exact against the pre-change output on that case;
  - `test_basic.py` still passes.
- **cshell:**
  - central-difference directional checks (smooth direction, `eig_tol` 10⁻⁸) of g_λ (γ fixed) and g_c, both relative and absolute, to < 10⁻³ relative;
  - lightweight tiny case end to end;
  - weighted mode bit-exact on a tiny case against `047a512`;
  - full `pytest tests/cshell`, CPU and GPU.

## 4. Validation

| Check | Method | Pass | Req |
|---|---|---|---|
| Regression guard (dshell constant_mass, cshell weighted) | tiny cases vs outputs from `047a512` / `main`, same machine | bit-exact | R5, R7 |
| dshell λ₁ analytic | Euler column, SS plate | ≤ 3 %, ≤ 5 %, converging | R6 |
| dshell vs cshell λ₁,₀, c₀ on solids | 0.4 mm, κ_b = 1 | ≤ 5 % (or explained) | R6, Q3 |
| cshell gradients | FD directional | < 10⁻³ | R1 |
| Acceptance | both grids, m = 0 | c ≤ c\*, λ₁ ≥ λ\*, saving > 0 | R3 |
| Abaqus comparison | table of c₀ and λ₁,₀ vs 159.76/844.57/63.05 N·mm and 3.19/10.32/12.12 | report only | — |

## 5. Phases and gates

| Phase | Work | Gate | You review |
|---|---|---|---|
| P0 | Pilots (CPU job): `test_basic.py` on aarch64; a dshell constant-mass run of the L-bracket timed at FE 0.8 and 0.4 mm (static + memory); capture regression goldens (dshell tiny, cshell weighted tiny) | tests pass, timings in STATUS | no |
| P1 | dshell `buckling.py` + tests; λ₁,₀ of the 3 solids (developer subagent, worktree in `/projects`) | Euler/plate pass; λ₁,₀ recorded | no |
| P2 (‖ P1) | cshell retarget (§3.4), requirements block, stress factors, DfAM defaults + FD tests + tiny case (main thread) | gradients < 10⁻³, suites pass, weighted bit-exact | no |
| P3 | dshell lightweight search, requirements block, stress factors, DfAM defaults, `dshell/cluster/` wrapper; tiny case | tiny case accepts a saving or stays solid with a reason; constant_mass bit-exact | no |
| P4 | Cross-check of solids: dshell vs cshell c₀, λ₁,₀; Abaqus table | ≤ 5 % or explained | no |
| P5 | Production: 3 cshell GPU jobs + 3 dshell CPU jobs (one per part), snapshot runs | all finish; acceptance evaluated | no |
| P6 | STL/STEP export, `webapp-reporting` report `docs/lightweighting/report.html`, READMEs, THEORY/STATUS, FUTURE_WORK, close-out | report complete | **yes** (end) |

## 6. Compute budget

- Slot cap **24 for this study** (Owen, 2026-12-14): dshell agent 8, main thread 16; P5 = 6 (3 GPU + 3 CPU).
- cshell: `--gpus=1`, ~1 h each (branch runs 29–38 min, +30 %) → about 3 GPU-h for production, plus about 1 GPU-h of tests.
- dshell: CPU socket shape (`--cpus-per-task=72`, `--mem` from P0 + 30 %). Estimate: 21 evaluations × (static + LOBPCG ≈ 2–4 min at 0.8 mm) ≈ 1–1.5 h per part, plus the 0.4 mm check (≈ 20–40 min, measured in P0). That is about 6 socket-h in total [estimate].
- Bulk outputs go to `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/runs_{cshell,dshell}/LWR_*`, symlinked as `runs_cshell/` (existing) and `runs_dshell/` (new). Small results are committed under `examples/{cshell,dshell}/runs_lwreq/<part>/`.

## 7. Decisions

Owen, 2026-12-14: D1 (a) 1.2 mm; D2–D4 Claude's recommendation; D5 σ_y 36.6, σ_UTS 48.3 MPa; D6–D8 yes (recommendations).

| # | Question | Options | Recommendation |
|---|---|---|---|
| D1 | Resolution floor (minimum wall) for both tools | (a) 1.2 mm = 3 × 0.4 mm; (b) 0.8 mm = 2 elements | **(a)**: 2 q1_im elements are marginal for local shell buckling. (b) saves more mass but rests more on under-resolved walls. |
| D2 | dshell grids | (a) optimise at FE 0.8 mm, check at 0.4 mm; (b) optimise at 0.4 mm, check at ~0.27 mm | **(a)** if the P0 0.4 mm check costs ≤ 1 h per part. 0.4 mm is then the "finest analysis grid" in both tools. |
| D3 | cshell λ₁ constraint form | (a) p-norm with adaptive normalisation (≈ λ₁, smooth); (b) plain p-norm (conservative up to 25 %); (c) mode-1 sensitivity only (non-smooth at crossings) | **(a)** |
| D4 | Knock-down κ_b in the λ constraint | (a) κ_b = 1 (raw λ₁, comparable with Abaqus λ₁); (b) 0.85 | **(a)**. It cancels in relative mode anyway and matters only for absolute λ\*. κ_b stays a reported key. |
| D5 | PA11 σ_y and σ_UTS for the reported factors | Your thesis values? Placeholder: σ_UTS = 52 MPa (HP PA11 datasheet), σ_y = 36.6 MPa (existing calibrated strength) | **Decided:** σ_y = 36.6 MPa, σ_UTS = 48.3 MPa (Owen, 2026-12-14) |
| D6 | dshell search | §3.3 (screen 4 k × 2 walls, refine 2 by secant, budget 20) vs exhaustive k with bisection (~60 evaluations) | **§3.3** |
| D7 | STEP export | (a) STL full-res + faceted STEP of a decimated mesh (≤ 200 k triangles, OCP sewing); (b) STL only | **(a)**. Abaqus can mesh either. |
| D8 | K_σ excluded within 2 mm of clamps in dshell too | yes (matches cshell) / no | **yes** |

## 8. Risks and stop conditions

- LOBPCG at 2–5 M DOF on CPU could be slow. Mitigation: AMG preconditioner, warm start, and optimising at 0.8 mm. **Stop** if the dshell 0.4 mm check exceeds 3 h or 200 GB per part.
- Mode switching or clustering in cshell can make γ oscillate. Mitigation: γ is frozen per iteration and damped (geometric mean with the previous value). Fallback: plain p-norm (D3 b) with a note.
- c₀ and λ₁,₀ depend on the grid. Relative references are re-evaluated per grid by design (R2), and absolute mode is unaffected.
- Thin walls at 1.2 mm on 0.8 mm dshell cells are only partly resolved. The 0.4 mm check grid with m = 0 is the guard.
- **Stop** if: the Euler/plate checks fail at converged resolution; cshell FD > 10⁻³ after a root-cause fix; a guard is not bit-exact; or a production job needs more than its slot or time budget.

## 9. Where each change lands

| File | Change |
|---|---|
| `dshell/buckling.py` (new) | K_σ assembly, LOBPCG/eigsh λ₁, mode diagnostics |
| `dshell/fe.py` | factor out free-DOF reduction; expose K_ff, AMG hierarchy |
| `dshell/optimise.py`, `mechanics.py`, `report.py`, `config.py`, `cli.py` | lightweight search, requirements, stress factors, DfAM defaults, STEP export |
| `dshell/cluster/{env.sh,run.sh,cpu_test.sh}` (new) | thin Slurm wrappers (CPU socket, `--mem` set) |
| `cshell/config.py`, `optimise.py`, `objective.py`, `fe_sparse.py`, `finalise.py`, `report.py`, `export.py` | λ₁ constraint, requirements block, factors, DfAM defaults, STEP |
| `tests/dshell/test_buckling.py`, `test_lightweight.py`; `tests/cshell/test_lwreq.py` | tests of §3.5 |
| `examples/dshell/*.json`, `examples/cshell/*.json` | unchanged unless overrides are needed |
| `dshell/README.md`, `cshell/README.md`, `docs/cshell/THEORY_continuous.md` (§§4.4, 5, 8.3), `docs/cshell/STATUS.md`, `INDEX.md` | defaults and their rationale, the old DfAM values, new modes |

## 10. Deliverables and close-out

- Report `docs/lightweighting/report.html` (`webapp-reporting`), indexed in `INDEX.md`. For each part and tool it gives: mass saving; c/c\* and λ₁/λ\* on both grids; accepted or solid kept (with reason); hollow regions or the wall-thickness distribution; yield and strength factors; run time and resources; the solid and uniform-shell references; the Abaqus comparison.
- `FUTURE_WORK.md` and the STATUS close-out.
- The study branch is pushed. Merging (PR #4 first, then this branch) is your call.
- Cleanup after your OK: the dshell worktree in `/projects` and the pilot outputs.

## 11. Additions (Owen, 2026-12-14, after approval)

Owen's additions to the brief are folded in here. They are part of the approved plan.

**A1. Uniform-shell comparator (required).** dshell gets `search.mode = "uniform"`: every region except the mounts is forced hollow (k = 0), with one common wall s. The lightest feasible s is found by safeguarded secant/bisection at the same c\*/λ\* requirements, with the same check grid and acceptance. It is its own run per part, with its own budget (`search.max_fe_evaluations`, default 8), and is reported even when it does not save mass.

**A2. cshell ablation switches (defaults unchanged).**
- `design.uniform_wall`: false (default) | true. When true, one scalar wall thickness t over all hollow regions replaces the per-vertex fields. d = 0, so there is no outward growth. The inner offset a = t on every hollow-allowed, non-passive vertex; where t reaches the section depth a^hi the vertex closes (solid) naturally. The growth schedule still chooses the hollow-allowed set, and MMA works on the one variable. The gradient is the sum of the per-vertex a-gradients, the filter is bypassed for a, and the minimum is still t_min.
- `design.taper_mm`: null (default = the phase filter radius r_f, the current behaviour) | 0 (hard solid-to-hollow step, = `design.taper = false`) | L > 0 (taper length L in mm, independent of r_f).
- Each switch gets a unit test and an FD check of the reduced gradient. A guard confirms the default path is unchanged (rtol 1e-6, below).

**A3. Run matrix on the three Fusion parts** (P5; every run starts from the solid and uses the same requirements unless the row varies them):

| # | Run | Tool | Variation | Per part |
|---|---|---|---|---|
| 1 | Solid | both | reference c₀, λ₁,₀ (and stress factors) on each grid | from runs 2–4 |
| 2 | Uniform shell | dshell | `search.mode = "uniform"` (A1) | 1 |
| 3 | dshell | dshell | default lightweight | 1 |
| 4 | cshell | cshell | default lightweight | 1 |
| 5 | cshell, uniform thickness | cshell | `design.uniform_wall = true` | 1 |
| 6 | cshell taper | cshell | `design.taper_mm` = 0, 1.5, 6 (default r_f = 3 mm in phase B) | 3 |
| 7 | Sensitivity: dshell segmentation | dshell | the 2 main segmentation thresholds, each at ½× and 2× its default (chosen from `segment.py`) | 4 |
| 8 | Sensitivity: cshell filter | cshell | `filter.radius_mm` phase B 2.0 and 4.5 (default 3.0; phase A scaled the same) | 2 |
| 9 | Sensitivity: margin | cshell | `requirements.margin` = 0 and 0.05 (default 0.02) | 2 |
| 10 | Sensitivity: continuation | cshell | (i) phase B only (no 0.8 mm phase); (ii) phase iteration caps doubled | 2 |

In total: cshell 11 runs per part (33 GPU runs, ~45 min each by the PR #4 timings, about 25 GPU-h), and dshell 6 per part (18 CPU runs, ~1–1.5 h each [estimate]). They run as two throttled job arrays driven by run tables (`docs/lightweighting/runs_cshell.csv`, `runs_dshell.csv`: name, part, overrides). The study cap is 24: cshell array `%16`, dshell `%8`. Wall time is about 2–3 h for cshell and 3–4 h for dshell [estimate].

**A4. Logging for every run.** cshell already writes `history.csv` (one row per iteration: objective, c/c\*, λ₁/λ\*, constraint values, timings, GPU/host peak memory). dshell gets an equivalent `history.csv`, one row per FE evaluation: stage, k, s, V/V₀, c/c\*, λ₁/λ\*, solver iterations, eigen iterations, seconds, peak RSS. After each array, `docs/lightweighting/scripts/collect_runs.py` gathers, per run: job ID, node, elapsed, CPU/GPU, MaxRSS (from `sacct`), peak GPU, and the decision and metrics from `summary.json`. It writes `docs/lightweighting/runs_summary.csv`. The report plots the convergence histories of every run.

**A5. Changes to phases.** P2 (cshell) is joined by P2b, the A2 switches (developer subagent, branch `study/lwr-cshell-ablation`). P3 adds A1 and the dshell `history.csv`. P5 is the run matrix A3, followed by `collect_runs.py`.

**Guard deviation (Claude, 2026-12-14, provisional).** Two runs of the unchanged code (`047a512`, weighted B3 guard) differ at about 1e-7 relative in J and 1e-10 in R_k: the GPU geometry chain uses atomics, which `fe.twogrid.deterministic` does not cover. So "bit-exact" cannot be met even by the old code against itself. The cshell guard is therefore rtol 1e-6 / atol 1e-9 on every non-timing history column, plus exact string columns and row count (`scripts/compare_guard.py`). The dshell (CPU) guard stays bit-exact.

## 12. Additions (Owen, 2026-12-14, second set)

- **B1. Buckling mode pages in both reports.** The first three λ modes, solid against final, with λ and global/local/BC tags. Shared tag rule, revised (Claude, 2026-12-14, provisional, for Owen): let E_v be the share of modal strain energy (½ φ_eᵀK_eφ_e) within 3·t_min (3.6 mm) of an interior void surface, and V_v the share of material volume in the same cells. A mode is **local** iff E_v > 0.5 and E_v ≥ 1.5·V_v, otherwise **global**. The first rule (E_v > 0.5 alone) tagged every mode of a thin shell local, because V_v ≈ 0.9 there. It is also tagged **BC** if more than 50 % lies within 2 mm of a clamped node. **Superseded 2026-12-14 (Owen): cross-section distortion tag** (`dshell/modetag.py`, rule `modetag/1`, branch `study/lwr-modetag`): local iff D > 0.3, where D is the modal-strain-energy-weighted share of each region's mode not explained by a rigid motion of each strut cross-section (one FE cell thick, along the skeleton) or of each joint and mount; cshell maps its elements to the dshell segmentation of the same part. Calibrated on voxel FE (Euler column and slender tube D = 0, short tube wall buckling D ≥ 0.54). E_v, V_v are still reported. Re-tagged: cshell default, uniformwall2, Pmode_dfamoff, dfamon; dshell rw2_default, rw_sharedwall, rw_uniform; other runs keep the former tag. Built by `python -m cshell modes` and `python -m dshell modes`, and the reports of all study runs are regenerated. Branches: `study/lwr-cshell-report`, `study/lwr-dshell-report`.
- **B2. Summary and capacity pages show c/c\* and λ₁/λ\*,** with c\*, λ\*, the reference mode and the margin. Strength appears only as the reported yield and strength factors. dshell's heuristic capacities stay as a labelled diagnostic.
- **B3. cshell fields mapped onto the dshell segmentation.** Per region: hollow area fraction and mean, median and minimum wall, for every cshell design. Output `docs/lightweighting/region_map/` (script, CSV, one figure).
- **B4. Two extra cshell runs per part:** `Pmode_dfamoff` (`requirements.capacity = "P"`: PR #4's P/P₀ ≥ 1+m in place of λ₁, DfAM off) and `dfamon` (c\*/λ\*, with the printability DfAM values: t_min 1.5, wall bias 0.2, v_min 3.0 mm and 30 mm³, escape holes on). Run-table rows 34–39, array 9385969 @ 1a44348. dshell has no P mode, so B4 is cshell only (Claude, provisional).

## 13. Additions (Owen, 2026-12-14, third set; approved 2026-12-14)

Items (2)–(5) of this set repeat §12 B1–B4, which are already done or under way: nothing is cancelled. New items:

- **C1. dshell per-region walls (new default `search.walls = "per_region"`; `"shared"` keeps the single wall).** For each region set k from the screen (best 2), each hollow region r gets its own wall s_r ∈ [t_floor = 1.2 mm, s_max]. Smooth partial-volume cells: fill fraction from a linear ramp of ψ across the cell (replacing the step-wise subcell average). Exact sensitivities:
  - ∂V/∂s_r: geometric;
  - ∂c/∂s_r = −Σ_e (∂vf_e/∂s_r) u_eᵀK⁰_e u_e;
  - ∂λ₁/∂s_r: from the mode, including the stress-redistribution term through one adjoint static solve per iteration (Owen: exact).

  Optimiser: SLSQP (min V s.t. c/c\* ≤ 1/(1+m), λ₁/λ\* ≥ 1+m), started from an optimality-criteria resize (equal strain energy per unit mass, then scaled until the binding requirement is just met). The repeated-mode handling follows cshell. Budget ~25 iterations per k (config). Each region's wall goes in `regions.csv`, `history.csv`, `summary.json` and a report page. Tests: FD of ∂V, ∂c, ∂λ₁ (< 1e-3), the existing suites, the constant_mass guard and a tiny case.
- **C2. Runs:** all 18 dshell rows rerun with per-region walls, plus `sharedwall` × 3 (new smooth cells, `search.walls = "shared"`). The earlier dshell results stay as the old shared-wall record.
- **C3. Masses:** `summary.json` `mass.solid_g` and `final_g` in both tools, with the solid checked against 63.5 / 43.7 / 88.8 g (Cantilever / L-bracket / MBB), tolerance 1 % (Owen). Existing runs are back-filled (masses only).
- **C4. Labels:** reported strength factors are named λ_Y = 36.6/σ̄ and λ_S = 48.3/σ̄ (σ̄ = the 0.995 von Mises quantile outside the 2 mm BC exclusion).
