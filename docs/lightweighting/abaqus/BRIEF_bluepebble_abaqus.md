# Brief: BluePebble session — Abaqus re-analysis of the lightweighted designs with the thesis BCs

Written 2026-12-14 for a Claude Code session on BluePebble that Owen leaves open overnight. It closes FUTURE_WORK item 1
of `docs/lightweighting/FUTURE_WORK.md`. The session is **active**: it submits each stage when the previous one
finishes, checks the results, fixes problems and keeps work moving until everything listed here is done or a stop
condition fires. Do not queue the whole campaign up front.

## 0. Start-up

1. Load the `bluepebble` skill and run its `scripts/check_env.sh`; follow `study-protocol` (PLAN.md not needed: this
   brief is the approved plan, Owen 2026-12-14; write `STATUS.md` and keep it current).
2. Repos (code in `$HOME`, everything bulky in `$WORK`, symlinked back; `$HOME` ≤ 15 GB, mandatory):
   - `shell-lightweighting`: `git fetch origin`, then branch `study/abaqus-reanalysis` from
     `origin/study/lightweight-requirements`. Work in `docs/lightweighting/abaqus/` (scripts, STATUS, report).
     Commit and push that branch often; never push `main` or the study branch.
   - `chapter4-requirements` (probably already at `$HOME/Chapter_4`): `git fetch`, read `origin/study/bounds`
     `models/build.py`, `models/final_analysis.py`, `models/final_chain.sh`, `models/post.py`, `models/fix_imp.py`, and
     `origin/study/abaqus-checks` `abaqus_checks/branchA/scripts/c10_sphere.py`. These define the thesis Abaqus setup
     and post-processing: reuse them, do not reinvent them.
3. Read in shell-lightweighting: `docs/lightweighting/STATUS.md` (results and "Closed"), `PLAN.md` §§1–3, §§11–13,
   `FUTURE_WORK.md`, `runs_summary.csv`, and `docs/lightweighting/watertight_export.md` if it exists yet.

## 1. Question and facts

**Question.** Under the thesis boundary conditions, do the lightweighted designs still meet c ≤ c₀ and λ₁ ≥ λ₁,₀, and
do the design-to-solid ratios from Abaqus agree with the tools' ratios? Then: their load capacity P_cap and governing
mode.

- Problem solved by the tools: min mass s.t. c ≤ c\*/(1+m), λ₁ ≥ (1+m)λ\*, m = 0.02, c\* and λ\* from each tool's own
  solid. Compliance binds in every accepted design; λ₁ has slack.
- Savings (Cantilever / L-bracket / MBB): cshell 6.85 / 10.67 / 19.10 %; dshell per-region walls solid / 3.98 / 5.46 %;
  uniform shell solid / 3.44 % (dshell) or 3.2 % (cshell `uniformwall2`) / solid.
- Tool BCs clamp every DOF of the bolt-hole faces. Thesis Abaqus BCs (chapter4 `build.py`, "req"): kinematic coupling
  of the bolt-hole walls to an encastre RP; uniform pressure P₀/pad area on the pad faces (MBB 0.5 MPa on 400 mm²);
  MBB also frictionless floor contact under the central feet. The tools' solid MBB differs from Abaqus by +36 % in c
  and −39 % in λ₁.
- Thesis solid values (req BCs, P₀ = 200 N): c = 159.76 / 844.57 / 63.05 N·mm, λ₁ = 3.19 / 10.32 / 12.12 (global).
- Material PA11 MJF: E = 1760 MPa, ν = 0.42, ρ = 1.04e-9 t/mm³; σ_y = 36.6 MPa, σ_UTS = 48.3 MPa; Riks tables A/B/C as
  in chapter4 `build.py`.

## 2. Designs

Source: Isambard `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/`.

| Design | Parts | File | Status |
|---|---|---|---|
| Solid | all 3 | the original solid, through the **same** mesh pipeline as the designs (`examples/parts/Solid *.step`, or the tools' `original` STL) | ready |
| cshell default | all 3 | `runs_cshell/LWR/default/<Part>/final_design.stl` (watertight, multi-shell; sealed voids are separate shells) | ready |
| Uniform shell | L-bracket | `runs_cshell/LWR/uniformwall2/L-bracket/final_design.stl` (Cantilever and MBB kept the solid) | ready |
| dshell per-region | L-bracket, MBB | `runs_dshell/LWR/rw2_default/<Part>/final_design.stl` **after** the watertight re-export (method in `docs/lightweighting/watertight_export.md`); the current dshell STL/STEP are not watertight: do not use them | add when ready |
| cshell `dfamon` | all 3 | `runs_cshell/LWR/dfamon/<Part>/` (lead-in to Chapter 8) | last, linear only, if everything above has passed |

Not re-analysed: the ablation and sensitivity variants.

**Transfer.** A direct copy is not possible (Isambard cannot resolve BluePebble; checked 2026-12-14): use the bundle and the laptop steps in `TRANSFER.md` (this folder). Original text: copy Isambard → BluePebble directly (scp between clusters, not OneDrive). Test with one small file first.
If outbound SSH from Isambard or inbound to BluePebble is blocked, pull from BluePebble, or stage through the laptop's
local disk; tell Owen if neither works. Record SHA-256 and size of every file copied.

## 3. Licences, slots and storage (BluePebble skill rules 5, 7, 8)

- **Abaqus tokens:** the total over all of Owen's running Abaqus jobs stays ≤ **800** (soft). Up to 1,200 only with
  Owen's approval for that batch; never above 1,200. Per job: 4 cores 76, 6 cores 94, 8 cores 111, 12 cores 135
  (formula 50·N^0.422 for others). Every `abaqus` command counts (solver, Riks, `cae noGUI`, `abaqus python`): parse
  `.dat`/`.fil` in plain Python where possible, which costs nothing.
- **Before every Abaqus submission:** add up the tokens of the running Abaqus jobs (all of Owen's work, from `squeue`
  and job names), then set the array's `%N` so the total stays ≤ 800 (e.g. 7 × 8-core = 777, or 5 × 12-core = 675).
  When linear and Riks jobs overlap, split the budget between them.
- **Over the cap or an RSE email:** `scontrol hold` pending Abaqus jobs, `scontrol requeuehold` the most recently
  started running ones, release one at a time, and tell Owen.
- **Slots:** ≤ 24 queued + running in total (an array counts its `%N`).
- **Storage:** meshes, decks, ODBs and results in `$WORK/shell-lightweighting/abaqus/`; delete scratch and `.odb` files
  not needed after extraction only with Owen's OK. Keep `$HOME` ≤ 15 GB.
- Minimum resources from timed runs plus ~30 %.

## 4. Stages

The session drives the stages itself: submit a stage, wait for it, check it, then submit the next. Independent
stages may overlap (e.g. S5 alongside S6) within the token and slot caps.

| Stage | Work | Abaqus | Check before moving on |
|---|---|---|---|
| S0 | Copy and validate designs: watertight, shell count, volume against the tool's `summary.json` mass (±0.5 %) | no | every ready design passes |
| S1 | Mesh array (CPU): fTetWild with a graded target size (≈ 0.6 mm in walls so the 1.2 mm minimum wall has ≥ 2 elements, ≈ 2 mm in bulk; gmsh as fallback), promote to C3D10, write orphan-mesh `.inp` with node/element sets for the hole walls (centres in chapter4 `final_analysis.py` `HOLES`, radii from the tool configs) and pad faces (planes/boxes in `examples/cshell/*.json`). Two sizes per design: coarse and ≈ ⅔ of it in the walls | no | mesh volume vs STL ±0.5 %; quality (no inverted or near-zero-volume elements); sets non-empty and the same counts as the solid where geometry is preserved |
| S2 | Pilot: L-bracket cshell, coarse, `*BUCKLE` + `*STATIC`, timed at 8 and at 12 cores | yes | runs cleanly; pick cores per job (12 only if it is meaningfully faster); size memory and time |
| S3 | Linear array: `*BUCKLE` (10 modes, Lanczos, from the unloaded base state) and linear `*STATIC` at P₀, req BCs, every ready design × 2 mesh sizes. MBB: reproduce exactly how chapter4's MBB `req` deck handles the floor contact in both steps | yes | all complete; parse results |
| S4 | Post (Python, no tokens): c, first 10 λ with mode shapes (images) and the global/local quantities E_v, V_v of `docs/lightweighting` PLAN §12 B1; σ̄ by the chapter4 sphere average (c10_sphere.py) and λ_Y = 36.6/σ̄, λ_S = 48.3/σ̄; mass from the mesh; ratios c/c₀ and λ₁/λ₁,₀ against the same-pipeline solid; the tools' ratios beside them; mesh convergence | no | stop conditions (§5) |
| S5 | Support bounds: chapter4 "min" and "max" BCs on every design at the converged mesh, linear static + buckle | yes | ratios under each BC |
| S6 | Riks A/B/C (NLGEOM, elastic-plastic, imperfection from mode 1 at scale 0.05 as in chapter4 `fix_imp.py`) at the converged mesh → λ_NL; then P_cap = P₀ min(λ₁, λ_S, λ_NL) and the governing mode, as in chapter4 `final_analysis.py` | yes | each run reaches its limit point or is flagged (chapter4 `riks_limit`) |
| S7 | Add the dshell designs (when the watertight export lands) through S0–S6; then the `dfamon` designs through S0–S4 | yes | as above |
| S8 | Collect `results.csv` (one row per design × BC × mesh) and a short HTML report (`webapp-reporting`) in `docs/lightweighting/abaqus/` | no | — |

Order of value if time runs short: S0–S4 for solid and cshell > S6 for solid and cshell > dshell through S4 > S5 >
dshell S6 > `dfamon`.

## 5. Stop conditions (stop that line of work, tell Owen in STATUS.md and the chat, carry on with the rest)

- The same-pipeline solid differs from the thesis values (§1) by more than 5 % in c or λ₁: the pipeline is suspect;
  find the cause before trusting any design ratio.
- A design fails to mesh, or its mesh volume differs from the STL by more than 0.5 %.
- The finer mesh changes c or λ₁ by more than 2 %: add a third, finer level for that design (allowed without asking
  if it stays within the caps).
- The MBB floor contact cannot be reproduced as in chapter4's `req` deck.
- Token total would exceed 800, or an RSE email arrives.
- A failure that the same fix does not cure twice.

## 6. Working overnight

- **Be active, but do not poll at short intervals.** Wait for each stage with one background `sbatch --wait` (or a
  dependent sentinel job) via the Bash tool's `run_in_background`, which re-invokes the session when it exits; set
  its timeout to the stage's wall time. If something can hang, also keep one long fallback check (≥ 20 min).
- **Pausable.** Every design × stage writes a done-marker (its result file). One idempotent `driver.sh <stage>`
  submits only what is missing or failed, within the caps, and records job IDs in `STATUS.md`. If the session is
  stopped, queued jobs carry on; resuming means reading `STATUS.md` and re-running the driver.
- **Record as you go:** `STATUS.md` (what is running, done, failed, decisions, next step) after every stage, and a
  pushed commit at least after each stage.
- **Morning summary for Owen** in `STATUS.md` and the chat: the requirement-check table (per design: c/c₀, λ₁/λ₁,₀,
  met or not, tools' ratios beside), the solid against the thesis values, mesh convergence, what Riks has produced,
  what is still running, tokens and slots in use, and decisions needed.
- Ask before any destructive action (deleting outputs, `scancel` on jobs this session did not submit).
