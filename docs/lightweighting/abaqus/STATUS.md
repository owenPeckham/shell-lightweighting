# STATUS: Abaqus re-analysis of the lightweighted designs with the thesis BCs

Plan: `BRIEF_bluepebble_abaqus.md` (approved, Owen 2026-12-14). Branch `study/abaqus-reanalysis` (from
`origin/study/lightweight-requirements` @ 246bf75). Machine: BluePebble (bp1-login01, x86_64; check_env OK 2026-12-14).
Worktree `$WORK/worktrees/shell-lightweighting/abaqus-reanalysis`; bulk in `$WORK/shell-lightweighting/abaqus/`
(`designs/`, `runs/<tag>/`, `code/<sha>/` job snapshots, `lists/`, `venv/`). Logs `~/shell-lightweighting/logs/`.

## Next (resume here)
1. S1 mesh array of the solids (20877380) → check `runs/*/…_mesh.json` (S0/S1 gates), then S2 pilot (solid L-bracket +
   MBB, 8 and 12 cores) → size S3.
2. Watch GitHub for Isambard's push of the designs (`scripts/watch_origin.sh`, background, 20 min); when it lands, add
   the designs to `scripts/designs.tsv` (`designs/<tool>/<run>/<Part>/`, SHA-256 recorded) and run S0 → S4.
3. S4 solid vs thesis gate (5 %), mesh convergence (2 %), then S6 Riks for solid + cshell.

Resume: `cd` to the worktree, read this file, `scripts/driver.sh <mesh|abq|post>` resubmits only what lacks its
marker (`MESH_OK`, `ABQ_OK`, `POST_OK` in `runs/<tag>/`).

## Decisions
- D1 (Claude, 2026-12-14, provisional): pipeline = chapter4 A5 (`requirements/scripts/a5` @ c320ddb, vendored in
  `scripts/vendor_ch4`, SHA-256 in SOURCES.md): deck text (coupling, pad pressure, MBB floor contact), solve + extract
  (`run_abq.sh`), `a5_post.py` (c, λ₁..₁₀, L5, mass, σ̄ sphere D = h_TO = c10_sphere measure). New: `lw_mesh.py`
  front end, because the designs are STLs (A5 imports STEP via OCC): fTetWild (pytetwild 0.4.2) with a wall-graded
  background size field (t/2 clipped to [0.6, 2.0] mm, grade 0.25), envelope 0.01 mm, C3D10 with straight mid-sides.
- D2 (Claude, provisional): step order Static (P0) → Buckle (perturbation, λ = 1 + μ), as A5/v2 `mkvar.py`. For the
  linear, contact-free Cantilever/L-bracket this equals the brief's "Buckle from the unloaded base state"; for MBB it
  is how the thesis req deck carries the closed frictionless floor contact into the buckle step (brief §4 S3).
- D3 (Claude, provisional): MBB reference λ₁ — reported against both 12.12 (frictionless, D5, the brief's value) and
  12.63 (chapter4 D25 bilateral judgement reference); the design ratios use the same-pipeline solid anyway.
- D4 (Claude, provisional): the solid goes through the same tetrahedraliser from the Fusion STEP
  (`examples/parts/Solid *.step`, tessellated by gmsh/OCC at ≤ 0.4 mm); the tools' `original.stl` is added as a
  second solid when it arrives (measures the export effect).
- D5 (Claude, provisional): the S2 pilot uses the solids (the brief's L-bracket cshell design is not on BluePebble yet).
- Transfer (Owen, 2026-12-14): Isambard pushes the designs to GitHub when its current work finishes; this session
  pulls regularly and analyses what it pushes (incl. anything else Isambard processed, e.g. dshell watertight export).

## Results
- S0 solids [measured, login-node check]: watertight, 1 shell each; tessellated volume vs OCC −0.045 / −0.031 /
  −0.059 % (Cantilever 60 996, L-bracket 41 972, MBB 85 326 mm³).

## Jobs and agents in flight
| What | ID | Commit | Waits on / triggers |
|---|---|---|---|
| S1 mesh, 6 solid rows (2 scales) | 20877380 | eff4fff | background watcher → S1 check, S2 pilot |
| GitHub watcher (all origin refs, 20 min) | bg shell | – | Isambard push → S0 of designs |

## Licences and slots
Abaqus tokens held 0 (2026-12-14 22:xx). Other jobs: 2 × OpenSim `setup_sweep` (no Abaqus). Cap 800 / 24 slots.

## Known problems
- No SSH from BluePebble to Isambard (Clifton); designs come via GitHub (above).
