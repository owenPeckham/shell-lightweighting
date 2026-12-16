# STATUS: Abaqus re-analysis of the lightweighted designs with the thesis BCs

Plan: `BRIEF_bluepebble_abaqus.md` (approved, Owen 2026-12-14). Branch `study/abaqus-reanalysis` (from
`origin/study/lightweight-requirements` @ 246bf75). Machine: BluePebble (bp1-login01, x86_64; check_env OK 2026-12-14).
Worktree `$WORK/worktrees/shell-lightweighting/abaqus-reanalysis`; bulk in `$WORK/shell-lightweighting/abaqus/`
(`designs/`, `runs/<tag>/`, `code/<sha>/` job snapshots, `lists/`, `venv/`). Logs `~/shell-lightweighting/logs/`.

## FIRE AND FORGET (Owen, 16 Dec ~07:50)
The feeder job `lw_feeder` finishes the study alone: remaining runs, Riks release (D14/D19/D20) and B/C (D16), one retry,
results.csv and **`report.html`** (`report.py`) every 5 min. When nothing is left it writes `$WORK/shell-lightweighting/abaqus/STUDY_DONE`
(with any row that failed twice) and stops. **Left then: commit and push results.csv, report.html, designs.tsv (compute nodes
have no git), the D13–D15/D18–D20 numbers per design in HANDOVER, the INDEX.md report row.**
Provisional rule (Claude): if a design's s1 mesh is the odd one out but s667 and s444 agree within 2 %, Riks is built at
s667; the table still shows the strict 2 % rule (dshell L-bracket).

## Current plan (Owen, 15 Dec evening, D17–D19; supersedes the order and ETAs given earlier)
Submission order (feeder `priority()`): (1) cshell Cantilever s667 and the s1 subspace rerun; (2) D19 Buckle-only reruns
`_bk1` and D18 `_fix`; (3) L-bracket linear rows; (4) Riks table A for Cantilever and L-bracket designs, B/C by D16;
(5) dfamon, then S5, Cantilever and L-bracket only. MBB: only `solidstl_mbb_*_fix`. Cap 578 until ABAQUS_DONE.
**Every λ₁/λ₁,₀ is provisional until the solid `_bk1` reruns are in** (results.csv: `meets` = pending D19).

## Next (resume here)
1. S1 mesh arrays 20878267 (solids), 20878096 (cshell designs), 20878174 (dshell) → check `runs/*/…_mesh.json` (S0/S1 gates), then S2 pilot (solid L-bracket +
   MBB, 8 and 12 cores) → size S3.
2. Designs (transfer 1) are in `designs/t1/` (copied from `bundle/` while TRANSFER_DONE existed; manifest re-checked
   34/34 OK; unpacked SHA-256 in `designs/t1/SHA256_unpacked.txt`). S0 array 20877468 (10 surfaces) → then S1 meshes
   for solidstl, cshell-default, cshell-uniformwall2 (dfamon rows commented out in designs.tsv until the rest pass).
3. dshell: transfer 2 ARRIVED 23:05Z (bundle watch stopped, its purpose done; checks at 22:42 none, 23:02 copy in
   progress). S0 20878173 + S1 20878174 (dshell-rw2_default L-bracket/MBB, 2 scales) → S3–S6 with the rest.
4. S4 solid vs thesis gate (5 %), mesh convergence (2 %), then S6 Riks for solid + cshell.

**CURRENT licence shares (Owen, approved in this session, 15 Dec ~23:00 UTC). TEMPORARY, until 07:00 GMT 16 Dec, then
back to 800 total / 578 / 467 (Owen's words, relayed: "Set the Abaqus license cap back from 1,600 to normal after 7am on
16th December"; the bluepebble skill stays unchanged). The feeder switches by itself, cancels its own queued jobs over
the normal shares at 07:00, and before that exceeds them only with jobs whose time limit ends by 07:00:** total over all of Owen's Abaqus jobs **1,600**; this study **1,156** until
ABAQUS_DONE, then **934**. Others: 444 (prerun + pf_*), then 666 (pf_*). Pool at the change: 3,111 of 5,600 QXT free.
The feeder pauses submissions while the pool has < 15 % free; if RSE emails, cut back as the skill says.

**[Superseded] Licence split after ABAQUS_DONE (15 Dec ~20:5x; relayed by another session, not yet confirmed by Owen here):** the
feeder then goes to **467** instead of 800 (`--restore-cap 467`), leaving 333 for the G5 and fixed-feet Chapter 5 MBB
solves (`pf_*`, channel generative-design issue 6). Total stays ≤ 800. Until then nothing changes (578 / 222). Return to
800 (`--restore-cap 800`, restart the feeder) when that session reports its solves finished, or if Owen says otherwise.

**Licence split (Owen, 15 Dec ~12:25):** feeder study cap **578** tokens for this study's `lw_*` Abaqus jobs, leaving
222 (two 8-core jobs) for chapter4-requirements `study/prerun` (`pr_abq_*`); total over all Abaqus jobs still ≤ 800.
The feeder returns to 800 by itself once `/user/work/ub19899/Chapter_4/prerun/ABAQUS_DONE` exists (logged
"restore: …"). abq_tokens.sh now prints all-held, all-pending, study-held, study-pending. To make room at once, the
just-started cshell L-bracket Riks A (20885956, 3 min in) was cancelled and its attempt counter reset (the feeder
resubmits it within the budget); 666 held → 134 free now, 222 once one more of this study's jobs ends.
Slurm: Claude-wide cap raised to 64 for a while (Owen); the feeder keeps its own 48-slot limit (counts all jobs).

**Unattended running (Owen 08:05: make the feeder a self-resubmitting Slurm job).** `scripts/feeder_job.sh` runs
`feeder.py` as Slurm job `lw_feeder` (1 core, 2 GB, 3 days; resubmits itself one hour before the limit; a second copy
exits at once). Every 5 min it: re-gates meshes that failed only the old pad rule; writes Riks decks (lw_riks.py) for
linear rows whose post is done; fills 800 − held − pending tokens with 8-core jobs in brief priority order (linear S3 →
Riks solids A/B/C → cshell designs → dshell → dfamon linear); resubmits a failed mesh once (20 h, 64 GB); retries a
failed Abaqus row once, then parks it (`FAILED_<stage>_x2` + log line) for a person; submits posts; runs collect.py
(results.csv). Memory capped at 64 GB linear / 96 GB Riks (out-of-core above; measured minimum 2.4–5.4 GB).
- Log: `$WORK/shell-lightweighting/abaqus/feeder.log`; job log `~/shell-lightweighting/logs/lw_feeder_<id>.out`.
- Stop: `touch $WORK/shell-lightweighting/abaqus/STOP` (exits within 5 min, no resubmission). Start: `rm` the STOP
  file, `sbatch docs/lightweighting/abaqus/scripts/feeder_job.sh`.
- Compute nodes have no git: jobs use `$WORK/…/abaqus/code/LATEST`, refreshed by any driver.sh call on the login node.
  After changing scripts: commit, then `ONLY="^NOMATCH " docs/lightweighting/abaqus/scripts/driver.sh abq 8` on the
  login node to move LATEST.
- Not automated (needs a session): interpreting parked rows / Riks stalls, the S8 report.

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
- D3 [replaced by D17/D18 for the MBB] (Claude, provisional): MBB reference λ₁ — reported against both 12.12 (frictionless, D5, the brief's value) and
  12.63 (chapter4 D25 bilateral judgement reference); the design ratios use the same-pipeline solid anyway.
- D4 (Claude, provisional): the solid goes through the same tetrahedraliser from the Fusion STEP
  (`examples/parts/Solid *.step`, tessellated by gmsh/OCC at ≤ 0.4 mm); the tools' `original.stl` is added as a
  second solid when it arrives (measures the export effect).
- Slots (Owen, 2026-12-14 22:3x): Slurm cap raised to **48** for this study; Abaqus token cap unchanged (≤ 800).
- D5 (Claude, provisional): the S2 pilot uses the solids (the brief's L-bracket cshell design is not on BluePebble yet).
- Transfer 1 (Owen, 2026-12-14 22:19): bundle at `$WORK/shell-lightweighting/abaqus/bundle` (TRANSFER.md on the study
  branch): solid (STEP + dshell 0.02 mm `original_tessellated.stl`), cshell_default ×3, uniform_shell L-bracket,
  cshell_dfamon ×3. The bundle STEPs are byte-identical to examples/parts. Solid rows: `solid_*` (STEP, D4) and
  `solidstl_*` (bundle tessellation; volume ref = summary mass.solid_g / ρ).
- (superseded) Transfer (Owen, 2026-12-14): Isambard pushes the designs to GitHub when its current work finishes; this session
  pulls regularly and analyses what it pushes (incl. anything else Isambard processed, e.g. dshell watertight export).

## Results
### S4 at 10:15 (2026-12-15) [measured, results.csv]
| Design | c/c₀ s1 / s667 | λ₁/λ₁,₀ s1 / s667 | tool c/c*, λ₁/λ* | met? | mode 1 (distortion / L5, BC) |
|---|---|---|---|---|---|
| cshell default L-bracket | 0.9749 / 0.9744 | 1.161 / 1.162 | 0.9812, 1.245 | **yes** (converged, Δλ −0.06 %) | global / local |
| uniform shell L-bracket | 0.9776 / pending | 1.636 / pending | 0.9809, 1.629 | **yes** (s1) | global, BC |
| dshell rw2 L-bracket | 0.9807 / 0.9812 | **0.682 / 1.009** | 0.9851, 1.104 | **not mesh-converged** (λ₁ +48 %) | local, BC (s1) |
| dshell rw2 MBB | 0.857 / pending | 0.943 / pending | 0.9821, 1.848 | λ₁ fails at s1; s667 running | global |
- dshell L-bracket: stop condition (finer mesh changes λ₁ > 2 %) → third level s444 (mesh 20884216, allowed by the
  brief without asking). s1 mode 1 is a local mode at the bolt-hole coupling (λ 7.01); s667 λ₁ 10.37.
- Riks rows of dshell HELD (FAILED_abq_x2 + HOLD_REASON.txt; not failures): their imperfection came from the s1 mode.
  Rebuild from the converged level once known (feeder restart with --riks-bases at that level).
- **All lightweighted designs extend outside the solid envelope** (outward wall growth is part of the tools' design
  space, TRANSFER.md "uniform outward d_u plus inner a_u"): 28–53 % of design surface points lie outside the solid
  surface, by up to 1.5–3.0 mm. The dshell MBB grows 2.5 mm below the floor plane (z = −2.5 at |x| ≈ 100–123 mm,
  outside the |x| < 100 feet contact of D6) and 1.3 mm above the top; a real part would rest on those protrusions.
  D12 [replaced by D17/D18] (Owen, 2026-12-15 10:3x): option (a) — keep the thesis condition (feet-only frictionless contact) and report it.
- dshell MBB c/c₀ 0.857 explained [measured, 10:40]: NOT the end protrusions (|x| 100–123, outside the contact). Load
  split solid / dshell: floor 60.5 / 81.3 N (30 / 41 % of P0), 4 bolts 139.5 / 118.6 N. Central slab |x| < 15 section
  areas solid → dshell: z 20: 28 → 55 mm² (+97 %), z 40: 76 → 262 (+243 %), z 49.5: 725 → 944 (+30 %), z 10: 306 →
  159 (−48 %), feet 400 → 401. The slender pad-to-feet struts grew outward (up to 2.5 mm per side), stiffening the
  pad→floor path; the floor contact makes that path dominant under the thesis BCs, whereas the tool's BCs (clamped
  holes, no floor) load it little (tool c/c* 0.982) [inference; s667 run will confirm the number].

### S4 so far (2026-12-15 04:45) [measured, results.csv; post 20882122, 20882268]
| Row | c N·mm | λ₁ | mass g | c/c₀ | λ₁/λ₁,₀ | tool c/c*, λ₁/λ* | vs thesis c, λ₁ |
|---|---|---|---|---|---|---|---|
| solid (STL) Cantilever s1 | 160.1 | 3.177 | 63.36 | 1 | 1 | – | **+0.22 %, −0.41 %** |
| solid (STL) L-bracket s1 | 845.7 | 10.28 | 43.62 | 1 | 1 | – | **+0.14 %, −0.39 %** |
| uniform shell L-bracket s1 | 826.8 | 16.82 (global, BC) | 42.23 | **0.9776** | **1.636** | 0.9809, 1.6287 | – |
| solid (STL) MBB s1 | 63.23 | 11.89 | 88.62 | 1 | 1 | – | **+0.29 %, −1.93 %** (vs 12.12; −5.9 % vs D25 12.63) |

**S4 solid gate PASSED for all three parts** (brief §5: ≤ 5 % in c and λ₁ vs thesis). MBB λ₁ −1.9 % matches chapter4's A5
pipeline on the Fusion STEP (11.956, −1.35 %, attributed there to the mesh family in frictionless-contact buckling).
**Mesh convergence, solids** (s667 vs s1): c +0.14 / +0.05 / +0.04 %, λ₁ −0.08 / −0.08 / +0.20 % (Cantilever /
L-bracket / MBB) → < 2 %, no third level. σ̄ (sphere D = h_TO, MPa) s1 / s667 vs thesis: 7.65 / 7.69 vs 7.551,
31.11 / 31.17 vs 30.919, 3.77 / 4.09 vs 3.753 (MBB σ̄ +8.6 % between meshes: reported, not a gate). ΣRF_z = 200.0 N
in every solid run; every solid mode global (distortion D ≤ 0.04).
Uniform shell L-bracket meets both requirements under the thesis BCs (mass −3.19 %; tool −3.18 %).
D9 check (same mesh, Static-first vs buckle-first): 4 of the first 5 λ agree to ≤ 0.02 %; Static-first has an extra
mode at 16.769 (−0.3 % vs D9 λ₁ 16.82) and D9 one at 17.017 → effect on λ₁ 0.3 %, inside the 2 % mesh tolerance.

- S0 solids [measured, login-node check]: watertight, 1 shell each; tessellated volume vs OCC −0.045 / −0.031 /
  −0.059 % (Cantilever 60 996, L-bracket 41 972, MBB 85 326 mm³).

- S0 bundle (gate passed) [measured, 20877534, runs/<tag>_s1/<tag>_s1_mesh.json]: all 10 watertight, consistent
  winding, one positive shell; volume vs the tool's summary 0.0000 % for every surface. Shells (voids): solid STL 1 (0);
  cshell default Cantilever 2 (1), L-bracket 2 (1), MBB 3 (2); uniform shell L-bracket 2 (1); dfamon 1 (0) each (escape
  holes, voids open). Faces 78–173 k (solid STL), 1.7–4.1 M (designs). The tools' solid volume is 0.10–0.14 % below
  the STEP's OCC volume (60 941 vs 61 023 mm³ Cantilever).

- dshell watertight export landed in git (22:39, `docs/lightweighting/watertight_export.md`, merged): expected for
  S0 of rw2_default — L-bracket 2 shells (1 void), MBB 3 (2), every edge used twice, volume vs field −0.073 / −0.061 %.
  The STL files themselves come with bundle transfer 2.

- Transfer 2 [measured 23:1x]: `sha256sum -c MANIFEST.sha256` 44/44 OK (re-run here); all 34 transfer-1 files
  byte-identical (unpacked SHA-256 vs designs/t1), so the t1 copies in use stay valid. dshell_rw2_default L-bracket/MBB
  copied to `designs/t2/` (unpacked SHA-256 in designs/t2/SHA256_unpacked.txt). dshell summaries have no `export`
  block: S0 volume ref = mass.final_g / ρ (SDF field volume), also records summary `final mesh`. Transfer log:
  origin/study/abaqus-transfer-log `TRANSFER_LOG.md`.

- S0 dshell (gate passed) [measured, 20878173]: rw2_default L-bracket 2 shells (1 void), 508 k faces, V 40 263.4 vs
  field 40 292.9 mm³ (−0.073 %); MBB 3 (2), 1.24 M faces, 80 571.6 vs 80 620.4 (−0.061 %); watertight, consistent
  winding; matches watertight_export.md. **S0 now complete for every design in the brief.**

- S1 first design mesh [measured, 20878096_6]: cshell-uniformwall2_lbracket_s1 — 890 885 C3D10 / 1 468 555 nodes,
  volume −0.015 % vs surface, min dihedral 9.9°, 0 slivers < 5°, min J ratio 1.0, void found as its own shell; 47 min,
  8 cores. Pad area 788.4 mm² = source surface 788.6 (−0.023 %), −1.45 % vs the 800 mm² footprint (exported pad edges
  rounded ~0.1–0.2 mm; load is exactly P0); hole walls r 4.253 vs 4.263 mm, area −1.3 %.
- D6 (Claude, 2026-12-15, provisional): the S1 pad gate compares the mesh with the source surface's pad (±1 %), not the
  nominal footprint; nominal deviation reported. Meshes written under the old rule are re-gated by `regate.py` (no remesh).
- Token counter fix: abq_tokens.sh first counted every job whose script contained "abaqus" (all study paths do) →
  777 reported while 0 real; now only module-load / `abaqus job|python|cae`. Real holdings were 0 throughout.

- D7 (Claude, 2026-12-15, provisional): mode tag = Owen's v2 cross-section distortion tag (modetag/1, D > 0.3 = local;
  superseded the energy tag 2026-12-14, pushed 23:57), vendored in scripts/vendor_lw, called as cshell/modes.py does
  (element-mean φ, U_e, element volume; strut sections of the segmentation cell size). Segmentation per part from
  `examples/dshell/runs/<Part>` @ 7f2cec1 (copied to `$WORK/…/abaqus/seg/`): same region ids, kinds and volumes (±1 mm³)
  as the current rw2_default regions.csv (L-bracket 19, MBB 36 regions; Cantilever not cross-checkable). The energy tag
  (E_v, V_v; brief / PLAN §12 B1), BC share and the thesis L5 type are reported beside it. Caveat (Isambard 01:28,
  open question for Owen on the study branch): one rigid fit per joint reads joint bending as distortion (dshell
  L-bracket modes 1–2 D 0.48/0.30 vs 0.19 per slice); D is stored per mode so a rule change needs no Abaqus rerun.

- S1 first solid [measured, 20878267_8]: solidstl_lbracket_s1 (bundle STL) 208 834 C3D10, all gates pass, pad
  799.97 mm², 12 min. The gmsh-tessellated STEP solids (`solid_*`) are the slow ones (sliver triangles).
- D8 (Claude, 2026-12-15, APPROVED by Owen 2026-12-15 07:5x; was provisional): reference solid for the ratios = `solidstl` (the bundle's 0.02 mm tessellation of
  the same STEP; its volume is the tools' `mass.solid_g`), `solid` (STEP via gmsh) kept as a cross-check and fallback.
  Brief §2 allows either ("Solid *.step, or the tools' original STL").

- S3 first attempt [measured, 20880182]: solidstl_lbracket_s1 solved cleanly (412 s solver, 14 GB, 8 cores);
  cshell-default_lbracket_s1: Static OK, Lanczos Buckle (μ ≥ −1 after Static) FAILED after 54 min with "number of
  eigenvalues found in the interval is different from the number expected" (Sturm count). My ABQ_OK marker was set
  anyway (extraction read the partial ODB): fixed, ABQ_OK now requires "COMPLETED SUCCESSFULLY"; its post (20881196,
  mine) cancelled before running.
- D9 (Claude, 2026-12-15, APPROVED by Owen 2026-12-15 07:5x; was provisional): Cantilever and L-bracket decks put the Buckle step FIRST, from the unloaded base
  state, min eigenvalue 0 (λ = eigenvalue) — the brief's S3 wording and chapter4's positive-only `reqpos` Lanczos for
  the L-bracket. No contact, so λ equals the Static-then-Buckle value. MBB keeps Static → Buckle (closed floor contact
  in the buckle step, D2). `redeck.py` rewrites existing decks (mesh unchanged, original kept as .inp.static_first);
  run_abq.sh applies it before every non-MBB solve; post reads lambda_offset. Both L-bracket S3 rows rerun (20881199),
  solid included, so solid and designs use identical decks.
- Pilot 8-core (20878913) started 01:34 on the Static-first deck (before D9): kept for the 8-core Static timing only.

- S2 pilot [measured, 20878912 / 20878913; cshell-uniformwall2_lbracket_s1, 890 885 C3D10, Static-first deck, both
  COMPLETED]: solver wall 3 710 s at 12 cores vs 4 392 s at 8 (−16 %), peak 34.9 / 34.5 GB. Token·time equal
  (0.50 vs 0.49 M token·s) → **8 cores per job** (7 concurrent within 800 vs 5); memory 48 GB (35 GB + 30 %); time
  2.5 h L-bracket, 5 h Cantilever/MBB designs (to be re-sized from S3).
- The 12-core pilot ran in the row's own directory on the Static-first deck; its outputs are kept in
  `runs/cshell-uniformwall2_lbracket_s1/static_first_pilot12/` (post 20881289, λ = 1 + μ) as a D9 equivalence check;
  the row reruns on the D9 deck (20881288).

- S1 reference solids (gate passed) [measured, 20878267]: solidstl C3D10 Cantilever 319 746 / 456 664, L-bracket
  208 834 / 316 845, MBB 469 030 / 644 438 (s1 / s667); pads 799.97–800.00 (400 MBB) mm²; 12–111 min, ≤ 18 GB.
  STEP-route solids (`solid_*`, cross-check only, D8) timed out at 2 h stuck in optimisation (1–2 GB): resubmitted
  6 h, niced (20881394).

- cshell-default_lbracket_s1 Lanczos failed again on the D9 deck (20881199_1, 98 min): the .msg lists 50 accepted
  eigenvalues of which **8 are ≈ 0 (3.3e-9 … 9.2e-6)**, then 11.99, 13.03, 13.68, … The mesh is one face-connected
  component (checked), supports fine (3 holes r 4.25 mm, ~4 700 nodes, 211 mm² each), Static step had no zero-pivot /
  singularity warning, distorted-element warnings are mild (42, quality ≥ 0.013; solid 13, uniform 22). So the zero λ
  come from local modes with very large geometric stiffness or a near-mechanism, not a singular K.
- D10 (Claude, 2026-12-15, APPROVED by Owen 2026-12-15 07:5x; was provisional, this row only so far): Lanczos minimum eigenvalue λ_min = 1 (a mode below 1
  fails the requirement tenfold, so it changes no conclusion; the physical spectrum starts at 11.99). Rerun 20882309.
  Diagnostic copy `diagzero-cshell-default_lbracket_s1` (20882310) extracts the modes with λ ≤ 1 and renders them, to
  see whether they mark a real defect (a loose flap or membrane in the export) or numerics. Deck with λ_min 0 kept as
  .inp.lmin0.

- S1 design meshes [measured, 05:3x]: PASS cshell-default Cantilever s1 (2 011 989 C3D10, 125 min), L-bracket s1
  (1 257 250) and s667 (1 362 231); dshell L-bracket s1 (654 493) / s667 (943 908) after re-gating (pad vs source
  −0.07 / −0.24 %; dshell pad itself −5.1 % vs the 800 mm² footprint, reported). dshell MBB pad vs source −1.9 / −2.0 %:
  the mesh's 0.6–2 mm boundary faces straddle the footprint line where the dshell pad extends to it (A5 imprinted the
  footprint into the STEP; impossible on an STL); load stays P0 exactly.
- D6b (Claude, 2026-12-15, APPROVED by Owen 2026-12-15 07:5x; was provisional): pad gate vs source ±3 % where the mesh cannot follow the footprint line
  (dshell MBB); the deviation is recorded per row (`pad_area_rel_src`, `pad_area_rel_nominal`).
- dshell MBB s1 mesh REJECTED: 4 052 929 tets with median edge 0.013 mm (min volume 1.8e-8 mm³) although its size
  field was normal and every other gate passed; s667 is normal (2 107 048, median 0.574 mm). New S1 gate: median edge
  ≥ ½ h_wall. D11 (Claude, APPROVED by Owen 2026-12-15 07:5x; this row): remesh with fTetWild envelope 0.02 mm (20882720).
- D10 extended (Claude, APPROVED by Owen 2026-12-15 07:5x): Lanczos lower bound λ ≥ 1 for EVERY deck (MBB: μ ≥ 0), via redeck.py in run_abq.
  The solids ran with λ ≥ 0 and have no modes below 3.17, so their results are unchanged by the bound.

- 07:45: cshell-default L-bracket s1 solved with the λ ≥ 1 bound (20882309, 7 602 s solver) → post chained to the
  zero-mode diagnostic (20882310, running). dshell L-bracket s1 solved (20882721_1, 1 117 s). dshell MBB s1 remesh
  (D11, envelope 0.02 mm): 841 725 C3D10, median edge 0.84 mm, pad −2.0 % vs source → passes (D6b), S3 20883277.

- 07:55: STEP-route solid meshes (`solid_*`, 20881394, 4.6 h in fTetWild optimisation) cancelled (mine): D8 approved, so
  they were a cross-check only and held 40 cores against my fair share. Nice removed from the cshell-default MBB s667
  mesh (20878745), now on the critical path.

- S6 Riks started (07:49): decks by lw_riks.py = chapter4 build.py riks recipe (plastic table A/B/C, *IMPERFECTION from
  the lowest positive mode × 0.05 mm via the linear row's .fil, *Static riks NLGEOM 0.02/1/1e-9/0.25, LPF ≤ 100,
  400 increments, pad U3 history); post by riks_post.py = chapter4 parse_sta + riks_limit. MBB Riks keeps the
  frictionless floor contact of the req condition (chapter4 saw hard-contact Riks stall; flagged if it does).
- Dfamon meshes (CPU, no tokens) started now so they are ready when the brief allows them (last, linear only): 20883304.

- Zero-mode diagnostic 1 (λ ≤ 1) found 3 negative eigenvalues (−8.34, −7.80, −4.79: reversed-load buckling, as
  chapter4 saw on the L-bracket), then re-shifted until its 3 h limit; diagnostic 2 brackets −1 < λ < 1
  (`diagzero2-cshell-default-lbracket-s1`, via the feeder). The λ ≥ 1 production run of that row completed (42 GB).

- **D13 (Owen, 15 Dec): stress measure σ̄ with sphere diameter D = 1.0 mm and a 1.0 mm excluded band** for every design
  and same-pipeline solid; λ_Y = 36.6/σ̄, λ_S = 48.3/σ̄, linear P_cap proxies P0·min(λ₁, λ_Y) and P0·min(λ₁, λ_S)
  (columns `sigma_bar_D1_MPa`, `lambda_Y_D1`, `lambda_S_D1`, `P_cap_Y_D1_kN`, `P_cap_S_D1_kN`, `P_cap_D1_governing`).
  The D = h_TO columns (0.84 / 0.71 mm) stay as secondary (`sigma_bar_MPa`, `lambda_Y`, `lambda_S`, `P_cap_*_hTO_kN`).
  Done from the kept field outputs (`d13_sigma.py`: vendored stress_measure with diam_mult = band_mult = 1.0/h_TO); every
  finished linear row kept its `_field.npz`, so nothing needs re-solving. New rows get it in run_post.sh; rows posted
  earlier are back-filled by the feeder (`run_d13.sh`). Check: solid L-bracket s1 σ̄ 28.16 MPa at D = 1.0 vs 31.11 at h_TO.
- **D14 (Owen, 15 Dec): primary mesh level = the one graded at t/3.** The size field is t/2 clipped to [0.6, 2.0] mm,
  times the scale, so scale 0.667 gives t/3 in the walls (clip [0.4, 1.33] mm): **tag `_s667` is primary** (column
  `primary`). Convergence is judged on c and λ₁ between s667 and each adjacent level (s1 coarser; s444 finer where it
  exists), ≤ 2 % (`converged_2pct`, `dc/dlambda1_vs_coarser`, `_vs_finer`). Non-converging designs: propose local
  through-thickness refinement or solid-shell elements, do not run without asking; ask before any job > 250 GB or 48 h.
  Riks (setup unchanged) stays at s1 where s1 and s667 agree within 2 % (solids < 0.25 %, cshell L-bracket 0.06 %);
  otherwise it is rebuilt at the primary level (dshell rows held for this).
- **[REPLACED by D17/D18] D15 (Owen, 15 Dec): MBB bilateral feet.** For every MBB design and its same-pipeline solid, an extra run `<tag>_bil`
  (`make_bil.py`): U3 = 0 on the feet faces (FEET_FACES: z = 0, |x| < 100, the D12 region), no contact and no floor;
  reported beside the frictionless-contact result, which stays. Judged against λ* = 12.63 (chapter4 D25, bilateral)
  and c* = 63.05. The feeder creates the decks for every meshed MBB row and runs them after the jobs already queued
  (priority after the linear rows, before Riks), within the token and slot caps.

- S6 solids, table A [measured .sta, 15:3x]: **Cantilever λ_NL 3.03** (limit at increment 42; λ₁ 3.177), **L-bracket
  λ_NL 3.41** (increment 35; λ₁ 10.28). Both ended past their limit by the riks guard. MBB still rising (LPF 10.4 at
  increment 73, λ₁ 11.89).
- Riks guard (feeder): `abaqus terminate` over the job's .cid socket, then extraction, once ≥ 60 increments past the
  first LPF maximum and below 90 % of it, or < 45 min before the Slurm limit. λ_NL = first maximum (riks_limit), unchanged.
- **cshell Cantilever s1: Lanczos count failed again** although bounded at λ ≥ 1; it had accepted **1.573 and 1.968**
  (then 5.50, 6.52, …) — real modes would mean λ₁/λ₁,₀ ≈ 0.50 and a failed requirement (tool 1.73). No mode shapes were
  written. Rerun with the subspace eigensolver (lowest 10, λ ≤ 12; .inp.lanczos_lmin1 kept) to settle it; the primary
  s667 run is still in Lanczos.
- L-bracket zero-mode diagnostic 2 (−1 < λ < 1): Lanczos accepted 0 eigenvalues before its 6 h limit → the 8 near-zero
  values of 20881199_1 were artefacts of the failed Lanczos pass, not modes of the design.

- **D16 [MBB part replaced by D17] (Owen, 15 Dec ~15:50): Riks tables.** Table A for every design. Tables B/C only where λ_NL (table A, a real
  limit point) governs P_cap and the next factor (λ₁ or λ_S at D = 1.0 mm) is within 10 % of it: the feeder decides per
  design (`BC_DECISION.json` in the riksA folder) and builds or releases B/C. Solids: cite chapter4's B/C
  (`results/test_comparison.csv`, λ_NL·P0): Cantilever B 0.610 / C 0.606 kN, L-bracket B 0.740 / C 0.639 kN, MBB no
  limit point; this study's table A: 0.606 / 0.682 kN. The 14 existing B/C rows are held (FAILED_abq_x2 +
  HOLD_REASON.txt, not failures). Report sentence: "plastic-table uncertainty changes P_cap by x %".

- **Uniform shell L-bracket is NOT mesh-converged** [measured]: λ₁ 16.82 (s1) → 13.74 (s667), −18 %; c +0.01 %. At the
  primary level λ₁/λ₁,₀ 1.337 (tool 1.629), c/c₀ 0.977: still meets. The earlier "1.636, agrees with the tool" was the
  s1 value. Its Riks A is held (s1 deck, D14). Open (Owen): third level s444?
- Solid MBB Riks A ended on its own (solver error, 6.3 h) at LPF 10.40 with no limit point: λ_NL ≥ 10.40 only.
- L-bracket zero-mode diagnostic 2: timed out with 0 eigenvalues accepted, so "artefact" is likely, not proven; held.

- **D17 (Owen, 15 Dec evening): stop all Abaqus work on the MBB designs.** The MBB feet are now fixed in all three
  translations in every chapter; the cshell and dshell MBB designs were optimised without support at the feet and will
  be re-optimised and re-analysed, so nothing run on the current ones is used. Held (FAILED_abq_x2 + HOLD_REASON.txt):
  every cshell-default_mbb_*, cshell-dfamon_mbb_*, dshell-rw2_default_mbb_* row and solidstl_mbb_* _bil and Riks rows (19).
  The feeder no longer reads any `_mbb_` row except `_fix`, and no longer makes `_bil` decks. Cancelled, both still
  queued: 20893555 (cshell MBB s667), 20893557 (dshell MBB s667); no mesh job was left (the cshell MBB s1 mesh had
  finished). MBB dropped from S5 and from the report. Finished MBB results kept, `superseded` = "superseded, D17".
- **D18 (Owen, 15 Dec evening): solid MBB with fixed feet**, `solidstl_mbb_s667_fix` and `_s1_fix` (`make_bil.py … fix`):
  FEET_FACES U1 = U2 = U3 = 0, no contact, Buckle first, minimum eigenvalue 1. Report c, λ₁, σ̄ (D = 1.0 mm). No Riks.
- **D19 (Owen, 15 Dec evening): eigenvalue-shift check before any more refinement** (chapter4 study/prerun,
  prerun/investigations/W6_HANDOVER.md: from a near-zero Lanczos shift λ₁ loses digits as the mesh gets finer).
  results.csv has `initial_shift` (.msg), `lambda1_valid` (|shift| ≥ 0.1 or subspace), `lambda1_source`, `lambda1_low_shift`.
  [measured] Affected: solidstl Cantilever s1 1.5e-7, s667 8.5e-8; solidstl L-bracket s1 1.3e-7, s667 6.8e-8; uniform
  L-bracket s1 7.0e-9 → Buckle-only reruns `<row>_bk1` (make_bk1.py: same mesh, minimum eigenvalue 1; c and σ̄ unchanged).
  Not affected (0.99): cshell L-bracket s1/s667, uniform s667, **dshell L-bracket s1 and s667 → its λ₁ +48 % is not this
  fault**. s444 held (20893556 cancelled while still queued); **Owen, 15 Dec 20:2x: release the dshell L-bracket s444
  after the D19 reruns** → the feeder does it once all five `_bk1` rows have solved (`release_after_d19`). Riks decks only where λ₁ is valid and s1/s667 agree within
  2 % (`riks_allowed`), modes from `_bk1` where one exists (lw_riks.py refuses a near-zero shift). The finished solid
  Riks A runs took their imperfection from near-zero-shift modes: compare those mode shapes with `_bk1` when it is in.
- Cantilever cshell jobs resized to run in-core (measured 129 / 152 GB): 165 / 190 GB, 12 h instead of 128 GB, 19–20 h.

- S5 support bounds ready (15 Dec ~20:50): `make_bounds.py` writes chapter4's min (distributing, LINEAR, hole walls) and
  max (kinematic, walls + washer annulus r ≤ 8 mm at x = 5 / z = 190) on the s667 mesh; 12 rows `<row>_min/_max` (solid,
  cshell default, uniform, dshell; Cantilever and L-bracket only), last in the feeder order, Buckle first with minimum
  eigenvalue 1. The mesh has no edge at r = 8: annulus nodes are those with r ≤ 8 (areas per hole in `s5_holes`).
  Check for the solids: chapter4 c = 245.12 / 139.28 (Cantilever min/max), 1162.7 / 767.41 N·mm (L-bracket).
- D19 reruns so far [measured]: solid λ₁ changes ≤ 0.03 % (Cantilever s1 3.1769, s667 3.1742 → 3.1752; L-bracket s1
  10.280 → 10.279): the solid references hold; L-bracket s667 and uniform s1 still to come.

- **D18 result** [measured, solidstl_mbb_s667_fix; s1_fix in brackets]: fixed-feet solid MBB c 61.83 (61.81) N·mm, λ₁ 20.256
  (20.259), σ̄ (D = 1.0 mm) 5.455 (5.463) MPa; mesh change ≤ 0.03 %: converged.
- **D19 solids complete** [measured]: L-bracket s667 λ₁ 10.272 → 10.274; all four solids change ≤ 0.03 %, converged. λ₁,₀
  is now valid: cshell L-bracket λ₁/λ₁,₀ 1.161, c/c₀ 0.974 (converged, **meets**). Uniform s1 rerun (20895169) is solving.

- Job sizing (15 Dec 23:2x; Owen, relayed: make best use of the licences): requests were far above need, so jobs waited
  for nodes. Measured: uniform s1 Buckle-only 1.47 M nodes in-core 4 192 s; 2.07–2.23 M nodes 5 800–7 600 s at 48–80 GB.
  Feeder now: ≤ 1.1 M nodes 1 h on `test`; ≤ 2.5 M 28 GB per M + 8; above that in-core 49 GB per M; time ~2× need, doubled
  on retry; at most 3 pending jobs over 100 GB. Queued jobs resized in place.

- S5 "min" [measured, 20897411 failed 23:18]: Abaqus's Lanczos refuses distributing couplings in *BUCKLE (chapter4's min
  was static only), so all `_min` decks use the subspace solver (lowest 10 modes, Buckle first). "max" keeps Lanczos.
- cshell Cantilever s1 (subspace) cut to 76 GB / 8 h so it can start tonight (estimate 00:24 instead of 14:13 UTC); s667
  stays in-core (180 GB / 7 h, estimate 10:38, 16 Dec). An in-core Buckle solve at 1.47 M nodes took 70 min.
- All five D19 reruns solved 23:03; dshell L-bracket s444 released and queued (20897337).

- **D19 complete** [measured]: uniform L-bracket s1 λ₁ 16.820 at shift 0.99, same as before (16.82). So neither non-converged
  L-bracket is explained by the shift: uniform −18 % (16.82 → 13.74), dshell +48 % (7.01 → 10.37), both at shift 0.99.
  2 % rule re-applied: cshell L-bracket and all solids pass; uniform and dshell fail. dshell third level approved and
  queued; **uniform third level (s444) proposed to Owen, not started.** Riks for both waits.

- **Why the uniform and dshell L-bracket λ₁ do not converge [measured, 15 Dec 23:4x]: bolt-hole rim modes.** The unstable
  low modes have E_bc = 1.00 (all strain energy within 2 mm of the coupled hole wall) and peak on the hole rim, where
  the kinematic coupling makes a stress singularity. They sit at λ × raw peak stress = 1 830–2 800 MPa, i.e. ≥ E
  (1 760 MPa): single elements losing stiffness in a linear analysis, not buckling of the part [inference, consistent in
  6 of 6 rows]. Lowest mode with E_bc ≤ 0.5: uniform **17.017 → 17.016** (s1 → s667, converged; λ/λ₁,₀ 1.656), cshell
  11.938 → 11.931 (already λ₁), dshell s667 10.368 (1.009), dshell s1 unknown (all 10 modes are rim modes).
  **Proposed to Owen (not applied):** λ₁ = lowest mode with E_bc ≤ 0.5, raw λ₁ kept beside it; more modes (30) where rim
  modes fill the list: dshell s1 rerun, and s444. A finer mesh alone cannot fix this. Check the cshell Cantilever's
  1.57 / 1.97 the same way.

- **S5 check on the solid Cantilever [measured, 23:51]:** c min 245.56 / max 140.21 N·mm vs chapter4 245.12 / 139.28
  (+0.18 / +0.67 %); λ₁ 2.707 / 3.302 (req 3.175), all modes away from the holes (E_bc ≤ 0.07). The subspace solver also
  returns reversed-load modes (5 of the 10 for min). cshell Cantilever s667 running since 23:28, s1 since 23:32.

- S5 solid L-bracket [measured]: c min 1 163.98 / max 771.56 vs chapter4 1 162.7 / 767.41 N·mm (+0.11 / +0.54 %).
- Test partition (16 Dec 00:40): dshell L-bracket S5 max solved in 25 min, 31 min all in, on 12 cores (20898259). The
  feeder gives linear rows ≤ 2 M nodes one attempt there (12 cores, 135 tokens), then the normal queue.
- After ABAQUS_DONE (23:58) the study share is 934; three queued jobs cancelled by me to get back within it (two cshell
  Cantilever S5 rows, dfamon L-bracket s667); the feeder resubmits them.

- **cshell Cantilever s667 (primary) MEETS both requirements [measured, 20893554, 16 Dec 01:15]:** c 156.42 N·mm, c/c₀ 0.976
  (tool 0.981); λ₁ 5.498, λ₁/λ₁,₀ 1.73 (tool 1.73); mode 1 global, E_bc 0.04 (not a hole-rim mode). Shift 0.99. The
  1.573 / 1.968 (and 6.518) of the failed s1 Lanczos pass do not exist here; its other values (5.498, 7.168, 8.320, 8.919)
  match this spectrum. Mesh convergence waits for the s1 subspace run (20893553, running). In-core: 1 h 42 min.

- **cshell Cantilever converged [measured, 16 Dec 03:01]:** s1 (subspace) λ₁ 5.4983 vs s667 (Lanczos) 5.4978 (−0.01 %), c/c₀
  0.977 / 0.976 → meets both, two solvers agree; its Riks A is released. dfamon: L-bracket converged (λ₁/λ₁,₀ 1.097,
  c/c₀ 0.953, meets); Cantilever s1 1.019 (meets by 2 %), s667 running.
- Riks A cshell L-bracket at 6 h: increment 33, LPF 3.74, rising (solid λ_NL 3.41); ~11 min per increment. Riks guard now
  stops 10 increments past the first maximum once below 97 % of it (was 60 / 90 %): λ_NL is that maximum either way.
- Feeder 16 Dec 03:5x: the 07:00 rule counts only jobs that may outlast 07:00; limits from measured times; uniform S5
  min (subspace, 1.73 M) overran 1 h on `test` → normal queue.

- **16 Dec 07:30:** limits back to 800 total / 467 for this study since 07:01 (automatic). **dfamon complete, both converged
  and meet both requirements** (s667): Cantilever c/c₀ 0.975, λ₁/λ₁,₀ 1.020; L-bracket 0.953, 1.097. S5 (ratios to the solid
  under the same support): dshell L-bracket max λ 0.973 (**fails**), c 0.994; min 1.202, 0.931; uniform max 1.659, 0.991.
  Riks A: cshell L-bracket increment 49, LPF 4.10, rising; cshell Cantilever started 06:24, ~15 min per increment. Left: s444,
  S5 cshell Cantilever and L-bracket min/max, uniform min.

- **D20 (Owen, 16 Dec ~07:50): λ₁ = the lowest positive buckling mode with at most half its strain energy within 2 mm of the
  coupled bolt-hole walls (E_bc ≤ 0.5).** Raw lowest mode kept as `lambda1_raw`; also `lambda1_E_bc`, `n_rim_modes_below`.
  Used for ratios, convergence, P_cap, the B/C rule and the Riks imperfection mode (lw_riks.py). Reason: the rim modes
  come from the stress singularity at the kinematic coupling and change with the mesh. Chapter 4 needs the same rule when
  its λ₁ values are compared. With it: dshell L-bracket s1 reruns its Buckle step with 30 modes (`_bk1`), s444 asks for 30.

## Jobs and agents in flight
| What | ID | Commit | Waits on / triggers |
|---|---|---|---|
| S1 mesh cshell designs: rerun of the timed-out rows | 20879917, 20878745, 20879982 | see Known problems | → regate if needed, S3 |
| S3 designs 80 GB: dshell L-bracket s1/s667, cshell-default L-bracket s667 | 20882721 | 6ca5566 | bg → post |
| S3 designs 150 GB: cshell-default Cantilever s1, dshell MBB s667 | 20882723 | 6ca5566 | bg → post |
| remesh dshell MBB s1 (envelope 0.02 mm, D11) | 20882720 | 6ca5566 | → S3 |
| cshell-default L-bracket s1 λ_min 1 (D10) + zero-mode diagnostic | 20882309 / 20882310 | ca44faf | bg → zero-mode renders, post |
| ~~S3 L-bracket rows (D9 decks)~~ solid OK, cshell-default Lanczos fail | 20881199 (was 20880182) | 6caaef9 | bg → driver post |
| ~~S2 pilot~~ done: 8 cores chosen | 20878912 / 20878913 | 8c2ae2b | – |
| S3 uniform L-bracket s1 (D9) + static-first cross-check post | 20881288 / 20881289 | c07d4e3 | bg → driver post |
| S3 reference solids (5 rows), 8 cores, 48 GB / 5 h | 20881400 | c265eb7 | bg → driver post |
| ~~S1 mesh solids (12 rows), 24 GB / 2 h~~ solidstl done; solid_* rerun 20881394 | 20878267 | ddbf805 | watch_array → S1 gate, S2 pilot |
| GitHub watcher (all origin refs, 20 min) | bg shell | – | any push → pull, check |
| ~~S0 bundle surfaces (10, incl. dfamon)~~ done, PASS | 20877534 | 3394a11 | bg watcher → S0 table |
| ~~bundle re-upload check~~ | stopped 23:1x: transfer 2 arrived | – | – |
| ~~S0 dshell (2)~~ PASS | 20878173 | 733ba98 | bg watcher → S0 table |
| S1 mesh dshell (4 rows), 48 GB / 4 h | 20878174 | 733ba98 | → S3 |

## Licences and slots
Abaqus tokens 05:40: 222 held + 555 queued = 777 (≤ 800). Other jobs: 2 × OpenSim `setup_sweep` (no Abaqus). Cap 800 tokens / 48 slots (Owen).

## Known problems
- **15 Dec 12:26–18:03, no Abaqus submissions (Claude's bug, fixed 81f1493).** The licence-split change made
  abq_tokens.sh print 4 fields; driver.sh still read 2, so every feeder submission failed with a syntax error. Jobs
  already running hid it until 15:27; tokens then went idle (none of this study's jobs from 17:37). Five jobs
  resubmitted 18:03 (20893553–57). The feeder now logs SUBMIT FAILED and stops the cycle. The 15:40 ETAs are void.
- TIMEOUT: dshell MBB s667 (8 h, 15:57) and cshell Cantilever s667 (9 h, 17:37) at 64 GB; rerun at 128 GB, ≤ 20 h.
- 01:25 fTetWild cost [measured, diagnostic 20879983 on the solid L-bracket STL; the runs were cut by a SIGPIPE in my
  grep, so no totals]: simplification + insertion ≈ 35 s at envelope 0.05 mm; the time goes into the optimisation
  passes (2–38 s each, up to 80 passes to energy 10), which the solids' CAD sliver triangles (min edge 0.0002 mm) keep
  from converging. Settings NOT changed (the solid must go through the same mesher settings as the designs);
  solids that time out are resubmitted at 6 h automatically when 20878267 ends.
- 01:30 queue: pilot start estimates 05:22 / 06:23 (Priority/Resources). `scontrol top` is not permitted; pending mesh
  arrays niced (+500) so the pilots rank first among my jobs, pilot memory 64 → 40 GB (A5's request for ~1 M-node
  meshes).
- 01:05 S1 timings [measured, 20878096]: design meshes need more than 2 h at the fine size and for the Cantilever
  (cshell-default L-bracket s1 63 min / 6.0 GB, uniform s1 47 min / 5.2 GB; Cantilever s1 and all s667 TIMEOUT at 2 h,
  peaks 11–24 GB). Resubmitted: Cantilever s1 20879917 (8 h/64 GB), MBB s667 20878745 (8 h/96 GB), the other four
  20879982 (10 h/48 GB). cshell-default L-bracket s1 re-gated → S1 PASS (1 257 250 C3D10, pad −0.024 % vs source).
- 01:10 solid meshes (20878267, 2 h) still inside fTetWild after 50–80 min although near-uniform 2 mm and ≤ 0.56 M
  faces: diagnostic 20879983 (test partition) times fTetWild on the solid L-bracket STL at envelope 0.05 vs 0.01 mm.
- 23:43: cshell-default_mbb_s667 (4.1 M faces, size 0.40/1.33 mm) OOM at 24 GB after 36 min in fTetWild edge
  splitting (MaxRSS 25.2 GB) [measured 20878096_5]; resubmitted 96 GB / 8 h as 20878745.
- 2026-12-14 23:02–23:16: two driver calls in the same second wrote the same task list (names had 1 s resolution), so
  "solids" array 20878096 ran the 8 cshell design rows (tasks 0–7, kept running) and read blank lines (task 8 failed,
  9–11 cancelled); the duplicate designs array 20878097 (same rows, same output dirs) was cancelled before starting.
  Fixed: mktemp list names. Solids resubmitted as 20878267.
- 2026-12-14 23:03: the 20-row 96 GB / 8 h mesh array (20877535, mine) had an estimated start of 02:51 (no backfill);
  cancelled and split by need (above); the solids started at once. Bundle check 2 (23:02): TRANSFER_DONE missing = re-upload in progress.
- Fixed (2026-12-14 22:4x): first S0 (20877468) and mesh arrays (20877380, 20877533) failed/cancelled before any work:
  sbatch runs a spool copy of the script, so `dirname $0` pointed at /tmp/slurmd. Scripts now take the snapshot
  path from `LW_CODE` (set by driver.sh). Both mesh arrays were mine (cancelled, resubmitted as 20877535).
- No SSH from BluePebble to Isambard (Clifton); designs come via GitHub (above).
