# Session brief: Isambard-AI — retarget dshell and cshell to lightweighting at the thesis requirements

Instructions for a Claude Code session on Isambard-AI. Start it with a one-line prompt pointing to this file.

---

## Context

Repository: `shell-lightweighting` (GitHub `owenPeckham/shell-lightweighting`), normally at
`$HOME/shell-lightweighting`; `git pull --ff-only` it (or clone it with `gh`). Keep code in `$HOME` and bulk data
(run outputs, fields, environments, caches) under `/projects/b6bl/owenpeckham.b6bl/home_data/<path relative to $HOME>`,
symlinked back (never symlink git-tracked paths). Read `INDEX.md`, `dshell/README.md`, `cshell/README.md`,
`docs/cshell/THEORY_continuous.md` §§1, 3–5 and 7–8, and `docs/cshell/STATUS.md` before planning. Load the
`isambard-ai` skill and run its `scripts/check_env.sh` first, and follow the `study-protocol` skill.

The two optimisers feed Chapter 5 of my thesis (post-generation hollowing), which minimises the mass of a
generatively designed part subject to performance requirements, and compares the result with the solid part and a
uniformly shelled one. Today:

- **dshell** (CPU, voxel FE) segments the part into mounts, joints and struts, makes each region solid or hollow with
  one common wall thickness, and holds the mass **constant** (Brent's method on one outer offset), maximising
  J = ½ ln K/K₀ + ½ ln P/P₀. Its capacity P is heuristic (Euler buckling of isolated struts with an assumed K_eff,
  plate formulas for local buckling, a stress quantile); it has **no eigenvalue buckling analysis**.
- **cshell** (GPU: Warp, cuDSS, two-grid fp64 PCG, block-Krylov buckling; developed on Isambard-AI GH200) optimises
  per-vertex wall thickness and offset fields with MMA. Its lightweight mode (`objective.type = "lightweight"`) is on
  branch `origin/worktree-cshell-lightweight` (draft PR #4, **not merged**): it minimises V/V₀ subject to
  ln K/K₀ ≥ ln 1.02 and ln P/P₀ ≥ ln 1.02, where P is a soft-min of a strength p-norm and global linear buckling.
  Read `docs/cshell/reports/lightweight_study.html` on that branch.

## Goal

Make both optimisers solve the same problem, with the same defaults:

> minimise mass, subject to compliance c ≤ c\* and lowest positive linear buckling load factor λ₁ ≥ λ\*,
> with mounts preserved and the stay-solid rule (return the solid, with the reason, if no feasible hollow design
> saves mass), and **no strength constraint** (stress is computed and reported, never constrained).

### 1. A lightweighting mode for dshell

- Add `objective.type = "lightweight"` (make it the default; keep the constant-mass mode as `"constant_mass"`,
  behaviour unchanged). Instead of restoring the mass, search the region states and wall thickness(es) for the lowest
  mass that satisfies both constraints. Propose the search in the plan (e.g. for each candidate region set from the
  existing ranked family, bisect the wall offset on feasibility, reusing `mass_sweep.csv` machinery); keep the FE
  budget explicit in the config.
- Add a **global linear buckling eigen-analysis** to dshell's voxel FE (geometric stiffness from the linear stress
  state, lowest positive eigenvalue by shift-invert `eigsh` or LOBPCG), because λ\* is a λ₁ requirement and dshell's
  heuristic capacity cannot be constrained against it. Verify it against an analytic Euler column and a plate case,
  and against cshell's λ₁ on the solid parts. Keep the heuristic estimates only as reported diagnostics.

### 2. Retarget both optimisers to c\* and λ\*, no strength constraint

- Constraints in both: c/c\* ≤ 1/(1 + m) and λ₁/λ\* ≥ 1 + m, with margin m (default 0.02, as in cshell, to absorb the
  difference between the optimisation grid and the re-score grid). Acceptance: both satisfied with m = 0 on both grids
  (cshell: optimisation and shifted grid; dshell: its grid and a finer check grid) and a positive mass saving.
- **Reference values.** c\* and λ\* are those of the solid Fusion part the run starts from. Because each tool's own FE
  and boundary conditions differ from the Abaqus analysis that set them in the thesis (the tools clamp every DOF of
  the bolt-hole faces; the thesis Abaqus model uses kinematic coupling, and frictionless floor contact under the
  central feet of the MBB beam), the default must be **relative**: c\* and λ\* are computed by the tool's own analysis
  of the starting solid on the same grid, so the constraints read c ≤ c₀ and λ₁ ≥ λ₁,₀ (plus margin). Also accept
  absolute values in the config (`requirements.c_star_Nmm`, `requirements.lambda_star`) for later inputs that are not
  the reference solid. Record which was used in `summary.json` and the report.
- For information only, the thesis Abaqus values at P₀ = 200 N are: c = 159.76 / 844.57 / 63.05 N·mm and
  λ₁ = 3.19 / 10.32 / 12.12 (cantilever / L-bracket / MBB beam). Compare the tools' solid c₀ and λ₁,₀ with these in
  the report and explain any difference by the boundary conditions; do not tune anything to match them.
- cshell: replace P (soft-min of strength and buckling) by λ₁ in the lightweight constraints. Keep the stress p-norm
  as a reported response (yield factor σ_y/σ̄ and strength factor σ_UTS/σ̄ in the summary), and keep the old
  `"weighted"` mode working.
- dshell: replace P in the lightweight mode by the new λ₁ and report stress the same way.

### 3. DfAM features off by default

In both tools, default to: no escape holes, as-built wall bias 0, no user keep-outs, and no MJF minimum void
(`v_min`) beyond what the numerics need. The minimum wall stays, but as a **resolution floor** (walls at least
2–3 elements of the finest analysis grid), not as the 1.5 mm printability limit; state the value and why in the
README. Every DfAM feature stays available behind config keys with its current value documented, so a later study
(thesis Chapter 8) can switch them on. Update `config.py` defaults, the READMEs and the THEORY/STATUS documents.

### 4. Start from the solid Fusion parts

Inputs are the three solid Fusion outcomes in `examples/parts/` (`Solid Cantilever.step`, `Solid L-bracket.step`,
`Solid MBB.step`) with their existing load and support configs (P₀ = 200 N). Each run starts from the solid.

## Platform

- Isambard-AI (aarch64, GH200). cshell already runs here with the Slurm scripts in `cshell/cluster/` (one GPU per
  part, ≤ 36 GiB GPU at production resolution); nothing heavy on the login node.
- dshell has so far run only on x86_64 desktops. Check that its dependencies (build123d/OCP in particular) install on
  aarch64 before planning around it; if a wheel is missing, propose the smallest fix (conda-forge, or a container)
  in the plan. dshell runs on CPU (2–4 cores, ~5 GB per part at 0.4 mm): give it a Slurm wrapper beside cshell's.
- Keep the code machine-independent (resources detected at run time, paths from config, CLI or environment; it must
  still run on x86_64). Request minimal resources from timed small runs plus ~30 %; respect the 8-slot cap.

## Way of working

1. Write `PLAN.md` (study-protocol template) covering items 1–4, the dshell search and buckling design, the tests,
   the runs and the stop conditions, and **wait for my approval** before writing code.
2. Branch from `origin/worktree-cshell-lightweight` into a new feature branch (do not merge PR #4 and never push to
   `main`). Commit and push the feature branch frequently, with `STATUS.md` kept current.
3. Tests: dshell buckling against analytic cases; finite-difference checks of every new cshell gradient (λ₁
   constraint, compliance ratio); both lightweight modes on a tiny case; the existing suites still pass.
4. Runs: dshell and cshell lightweight on all three parts, plus the solid and a uniform-shell reference at the same
   requirements if cheap. Report per part: mass saving, c/c\* and λ₁/λ\* on both grids, accepted or solid kept (with
   reason), hollow regions or wall-thickness distribution, yield and strength factors (reported only), and run time
   and resources. Export the final designs as STEP/STL for re-analysis in Abaqus later (not part of this session).
5. Finish with a short `webapp-reporting` HTML report in `docs/` and a summary of what changed, what was verified and
   what is still open. Ask me before any destructive action.
