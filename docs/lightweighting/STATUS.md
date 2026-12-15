# STATUS: lightweighting at the thesis requirements

**Updated:** 2026-12-14 · **Plan:** `docs/lightweighting/PLAN.md` (approved, Owen 2026-12-14) · **Branch:** `study/lightweight-requirements` · **Machine:** Isambard-AI (login41), `check_env.sh` OK
**State:** closed (2026-12-14), awaiting Owen's review

## Morning summary (2026-12-15, ~01:50 UTC)

- **Merged to main:** PR #4 (P-based lightweighting, merged 01:42) and then PR #6 (this study, merged 01:43; main @ 628830f). This branch is kept because the BluePebble brief branches from it; it equals main plus this summary.
- **Final tests on the merged head:** cshell CPU (9418771) and GPU (9418772) pass; dshell 33 passed (9418773); test_lightweight 4/4 after updating the solid-mode check to the energy tag (9421683).
- **Report** `docs/cshell/reports/lightweight_requirements.html` rebuilt (78/78 part-runs; superseded runs deleted). Remaining flags are documented: the old `governing` label in cshell summaries, and the L-bracket dshell λ1/λ* falling from 1.41 to 1.10 between grids (still accepted).
- **Watertight dshell export** done and verified (L-bracket 2 shells, MBB 3 shells, every edge used twice, mass −0.07 %); record in `docs/lightweighting/watertight_export.md`. Alpha-wrap was rejected because it fills sealed voids.
- **Mode tag v2** (cross-section distortion, D_crit 0.3): all cshell finals global; dshell L-bracket modes 1–2 local (sensitive to the joint fit, open question 1 below). Only the 12 report runs were re-tagged; the others keep the v1 tag, labelled in their modes.json.
- **Abaqus bundle** (`/projects/.../shell-lightweighting/abaqus_bundle`, MANIFEST.sha256) includes the dshell designs. The laptop transfer to BluePebble watches for them (branches study/abaqus-transfer-log and study/abaqus-reanalysis exist on origin).
- **Cleaned up (Owen's OK):** 8 worktrees, 9 merged branches (local and remote), superseded run dirs (~8 GB).
- **Decisions for Owen:** (1) mode-tag joint fit (per region, as implemented, or per skeleton slice); (2) `governing` label: fixed for new runs; back-fill the old summaries?

## Next (resume here)
0. After dshell array 9385748: rerun `source cshell/cluster/env.sh; R=/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting; python docs/lightweighting/region_map/region_map.py --cshell-root $R/runs_cshell/LWR --dshell-root $R/runs_dshell/LWR/default --fallback-dshell examples/dshell/runs --out docs/lightweighting/region_map` (17 s).
1. dshell agent (P0, P1, P3, + §11 A1/A3-keys/A4) on `study/lwr-dshell` (worktree `/projects/b6bl/owenpeckham.b6bl/home_data/worktrees/shell-lightweighting-dshell`); hand-over `docs/lightweighting/dshell_HANDOVER.md` there.
2. cshell-ablation agent (§11 A2: `design.uniform_wall`, `design.taper_mm`) on `study/lwr-cshell-ablation` (worktree `.../worktrees/shell-lightweighting-cshell-abl`).
3. Main: cshell default runs (array 9381768, snapshot bf5104f) → check, then the non-ablation sensitivity rows (margin 0/0.05, filter 2.0/4.5, schedule B-only / caps ×2); CPU suite 9381222 result; merge agents; ablation and dshell rows; P4 cross-check; collect_runs.py; report.

## Decisions
- Plan approved; D1 1.2 mm resolution floor; D2–D4 Claude's recommendations (FE 0.8 opt / 0.4 check for dshell; adaptive-normalised p-norm λ₁ for cshell; κ_b = 1 in constraints); D5 σ_y = 36.6 MPa, σ_UTS = 48.3 MPa; D6–D8 as recommended (Owen, 2026-12-14).
- Slurm slot cap raised to **24 for this study** (Owen, 2026-12-14): dshell agent 8, cshell-ablation agent 4, main 12. (`job_budget.sh` still reports against 8.)
- Owen's additions A1–A5 (PLAN §11), 2026-12-14.
- Slot cap raised to **36** (Owen, 2026-12-14 10:45 UTC): dshell agent 12, cshell-ablation agent 4, main 20.
- D-A2 (Claude, 2026-12-14 11:50, provisional): `design.uniform_wall` with d = 0 is infeasible by physics (inward-only removal always raises c; runs uniformwall Cantilever/L-bracket returned the solid). Redefined as two scalars, uniform outward offset d_u and inner a_u (wall d + a uniform; dshell's uniform shell d = s, a = 0 is a special case). Ablation agent resumed; runs `uniformwall2`.
- margin0 runs rejected on all parts (opt c/c* 1.000, shifted 1.001): evidence for m = 0.02.
- Owen's second additions B1–B4 (PLAN §12), 2026-12-14 ~11:55.
- Guard tolerance rtol 1e-6 for cshell (Claude, 2026-12-14, provisional): old code not bit-reproducible.

## Gates and code state
| Gate / piece | Commit | Evidence | Result |
|---|---|---|---|
| Plan | d66c538 | PLAN.md | approved |
| Owen's additions | 68c6436 | PLAN §11 | folded in |
| P0 cshell guard | 047a512 golden (job 9381026, rep 9381299) vs wip1 (9381218) | `runs_cshell/LWR_guard/` | PASS rtol 1e-6 (old code not bit-reproducible: deviation, PLAN §11) |
| P2 cshell retarget | bf5104f | GPU 9381220: FD floor_L 1.8e-4, floor_K 1.2e-5; 1 mock test fixed after | pass (CPU suite: 9382746 pass) |
| P2b cshell ablation switches | 642b66b (`study/lwr-cshell-ablation`) | FD V/V0 1.3e-5, floor_K 5.9e-5, floor_L 8.9e-5 (9382674, 9383337); guard PASS (9382134); full suites 9383179 / 9382752 pending | pass (suites pending) |
| P1/P3 dshell | 05b7792 merged (404a02a) | 15 tests (9383791); Euler +0.06 %, plate −1.7 %; K_σ FD 1e-13; LOBPCG vs ARPACK 6e-10; constant_mass guard rtol 1e-6 (old code differs ~1e-13 run to run) | pass |
| P4 solids dshell vs cshell (0.4 mm) | 9381723 vs 9381768 | c0 within 0.03 %, λ1,0 within 0.45 % (L-bracket 0.44 %) on all three parts | pass |
| cshell CPU suite (90 min) | 047a512 (9382745) vs bf5104f (9382746) | no F/E markers, no FAILED lines in either (pytest count line missing from both logs) | pass |
| cshell ablation array | 642b66b (9384215) | 12/12 complete; taper saving falls with length (MBB 19.3/19.3/19.1/18.8 % for 0/1.5/3/6 mm); uniformwall (d = 0) solid as expected | done |
| B3 region map (provisional) | 9eaeb32 | pre-study dshell segmentation; area sums vs summary ≤ 4.6e-5; rerun after dshell array 9385748 (command in region_map.py docstring / analyst note) | final (rerun with study segmentation, ≤ 1.7e-4) |
| B1/B2 dshell report | c2b033f (merged) | `python -m dshell modes`; mode page + c*/λ* pages; 18 passed (9389473); λ1 from modes vs runs ≤ 6e-12 on all 18; re-tag array 9389472 | pass |
| Report | 94dfd78 + scripts | `docs/cshell/reports/lightweight_requirements.html` (13.2 MB, 58/60 part-runs); rebuild `sbatch docs/lightweighting/scripts/report_job.sh` | built (pending: uniformwall2, cshell modes) |
| C3/C4 cshell (mass check, λ_Y/λ_S labels) | e17b18b | CPU job 9393506: lwreq/lightweight/finalise/report tests, no F/E | pass; back-fill after regen 9390390 |
| STEP export (D7) | bf5104f | 9381468: MBB LW1 3.76 M → 200 k faces, STEP vol rel −1.3e-4, 5.3 min, 5.8 GB | pass |

## Jobs and agents in flight
- dshell per-region walls developer (PLAN §13 C1/C2, `study/lwr-dshell-walls`, worktree `.../worktrees/shell-lightweighting-dwalls`, 22 slots) → rw_* runs.
- cshell mode regeneration 9390390 (39 run dirs) → then `backfill_mass_check.py` on runs_cshell/LWR/*/*, report rebuild.
| Job ID / agent | Snapshot commit | What | Submitted | Watcher → triggers |
|---|---|---|---|---|
| developer (dshell) | d66c538 → `study/lwr-dshell` | P0, P1, P3 dshell + §11 | 2026-12-14 | completion notification → merge, P4 (8 slots) |
| developer (cshell ablation) | bf5104f → `study/lwr-cshell-ablation` | §11 A2 | 2026-12-14 | completion → merge, ablation rows (4 slots) |
| 9381768 (array 1-3%3) | bf5104f | cshell default lightweight, 3 parts → `runs_cshell/LWR/default/<Part>` | 2026-12-14 | watch_jobs → check, launch sensitivity rows |
| 9382491 (array 4-21%18) | bf5104f | cshell sensitivity: margin 0/0.05, filter 2.0/4.5, schedule B-only, caps ×2 (rows of `runs_cshell.csv`) | 2026-12-14 | watch_jobs → collect |
| 9385748 (array 1-18%18) | 3bbe905 | dshell: default, uniform, joint_k 0.8/3.2, min_region_fraction 0.001/0.004 × 3 parts → `runs_dshell/LWR/<name>/<Part>` | 2026-12-14 11:43 | watcher → collect |
| 9385969 (array 34-39%6) | 1a44348 | cshell B4: Pmode_dfamoff, dfamon × 3 parts | 2026-12-14 11:58 | watcher → collect |
| agents | — | B1/B2 cshell report (`study/lwr-cshell-report`), B1/B2 dshell report (`study/lwr-dshell-report`), B3 region map (analyst, `docs/lightweighting/region_map/`), uniformwall2 (ablation agent) | 2026-12-14 12:00 | completion → merge |
| 9384215 (array 22-33%12) | 642b66b (ablation branch) | cshell ablation rows: uniform wall; taper 0 / 1.5 / 6 mm | 2026-12-14 11:15 | watcher → collect |
| 9381028 / 9381041 | 047a512 | baseline CPU/GPU suites | 2026-12-14 | for comparison with 9381222 |

## Results so far
Bulk outputs: `runs_cshell/LWR*`, `runs_dshell/LWR*` (symlinks to `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/`).

cshell default lightweight, array 9381768 @ bf5104f, `runs_cshell/LWR/default/<Part>/` [measured]:

| Part | Decision | Mass saving | c/c* opt / shift | λ1/λ* opt / shift | c0 (N·mm) vs Abaqus | λ1,0 vs Abaqus | yield factor (solid) | min / median wall | time, peak GPU |
|---|---|---|---|---|---|---|---|---|---|
| Cantilever | accepted | 6.8 % | 0.9804 / 0.9811 | 1.728 / 1.729 | 158.92 vs 159.76 | 3.282 vs 3.19 | 10.34 (8.98) | 1.195 / 1.970 | 25.5 min, 20.8 GiB |
| L-bracket | accepted | 10.7 % | 0.9804 / 0.9812 | 1.245 / 1.245 | 842.14 vs 844.57 | 9.917 vs 10.32 | 2.71 (2.65) | 1.197 / 1.835 | 22.7 min, 14.0 GiB |
| MBB | accepted | 19.1 % | 0.9804 / 0.9814 | 1.140 / 1.138 | 85.70 vs 63.05 | 7.348 vs 12.12 | 18.15 (13.34) | 1.198 / 2.052 | 32.7 min, 25.3 GiB |

Compliance binds on all three; λ1 has slack. MBB solid differs from Abaqus by BC (Abaqus: floor contact under the central feet; tools: bolt holes only). The P-based PR #4 savings were 2.4 / 3.9 / 14.9 %.

dshell matrix, array 9385748 @ 3bbe905 (18/18 COMPLETED, 7–42 min, 2.5–12 GB) [measured]:
- Cantilever, MBB: solid kept in every variant (default, uniform, joint_k 0.8/3.2, min_region_fraction 0.001/0.004). Rigorous for the uniform shell: at the wall where V/V0 = 1.000, c/c* = 0.988 (Cantilever) and 1.064 (MBB) > 1/1.02, and c falls monotonically with s, so no mass-saving uniform shell is feasible at the study margin m = 0.02 (at m = 0 the Cantilever is not ruled out: c/c* 0.988 < 1 at equal mass, so a small saving may exist). Region-set screens show the same trend (ln–ln fits).
- L-bracket: 3.39 % saving in every variant (winner k = 0, uniform shell, s = 1.685 mm), c/c* 0.980 / 0.986, λ1/λ* 1.695 / 1.690 (opt / 0.4 mm check); first mode local (80 % energy near voids).
- Segmentation sensitivity: no effect on the decision (all variants pick k = 0 or solid).
Region map rerun with the study dshell segmentation: 38 part-runs, area sums vs summary ≤ 1.7e-4.

cshell B4, array 9385969 @ 1a44348 (6/6, 26–47 min) [measured], all accepted:
| Part | default (c*/λ*, DfAM off) | Pmode_dfamoff (P, DfAM off) | dfamon (c*/λ*, DfAM on) | PR #4 (P, DfAM on) |
|---|---|---|---|---|
| Cantilever | 6.8 % | 6.8 % | 2.4 % | 2.4 % |
| L-bracket | 10.7 % | 7.1 % | 6.1 % | 3.9 % |
| MBB | 19.1 % | 19.1 % | 14.9 % (λ1/λ* 1.020: near binding) | 14.9 % |
The strength constraint costs mass only on the L-bracket. DfAM costs mass on all three parts and accounts for the whole PR #4 gap on Cantilever and MBB.

cshell uniformwall2 (two scalars d_u, a_u; ablation branch 459b313/012d303; jobs 9389086, 9390655) [measured]: Cantilever solid kept (best J −1.75 %), L-bracket 3.2 % accepted (c/c* 0.980 / 0.981, λ1/λ* 1.63), MBB solid kept (J −1.66 %). Agrees with the dshell uniform shell (solid / 3.39 % / solid): uniform walls cannot meet c ≤ c0/1.02 with a mass saving on Cantilever and MBB; grading plus partial closure (cshell default 6.8 / 10.7 / 19.1 %) can.

## Pilot timings and budget used
| Case | Wall time | Resources | Slots used / cap |
|---|---|---|---|

## Per-region walls (PLAN §13), first matrix 9397173 @ a123e57 [measured]
FD (coarse L-bracket, 15 regions): ∂V 1.1e-4, ∂ln c 1.1e-4, ∂ln λ1 (exact, with adjoint) 6.3e-5, aggregate 7.2e-5; dshell suite 23/23, constant_mass guard identical (9397174/5). L-bracket rw_default 3.98 % (walls 1.27/1.58/2.01 mm, 15 hollow; c/c* 0.980/0.985, λ1/λ* 1.41/1.10) vs shared wall 3.44 %. Cantilever and MBB were solid kept, BUT k = 0 was never optimised there (ranking by least violation), while rw_jointk08 MBB saved 5.96 % at k = 0. Fixed (always optimise k = 0, PLAN §3.3; ec50e7d). 15 rows rerun as rw2_* (array 9401756). The rw_* dirs are kept as a record.
Merged into the study branch: walls (3a9a712), cshell report (conflicts resolved), ablation (ee7d7b7). Suites on ee7d7b7: cshell CPU 9401782 pass (no F/E); dshell 9402027 22 passed + 1 test-harness failure (test_walls `_out()` made a new mkdtemp per call), fixed and test_walls 5/5 passed (9404669); cshell GPU 9401783 pass (no F/E).

## Known problems
- cshell `summary.json` `governing` in lightweight runs was the old strength/buckling soft-min label ("buckling" while c binds). Fixed for future runs (governing = binding requirement); the report derives it from c/c* and λ1/λ*.
- FIXED 2026-12-14 (study/lwr-watertight, aeba65d, merged 6bf8d78): dshell meshes are watertight multi-shell and STEPs are closed solids; all 18 accepted runs re-exported (array 9414371; suite 28 passed, 9414379). Checked independently (job 9416006): L-bracket 2 shells, MBB 3 shells, every edge used twice, mass vs summary −0.07 %. Record: docs/lightweighting/watertight_export.md.
- Global/local tag: even the normalised rule (E_v > 0.5 and E_v ≥ 1.5 V_v) tags the L-bracket shell's strut-bow modes local (E_v/V_v 1.7–2.2; the solid mounts dilute V_v). Kept as provisional, with E_v and V_v reported; open question for Owen (per-region normalisation, or a cross-section-distortion measure, THEORY §4.4(c)).
- Session restarted ~11:10 UTC; the dshell agent was auto-restarted; the cshell-ablation agent's report was lost (its commit 642b66b carries the results).
- none yet


## Closed (2026-12-14)

**Final results** (mass saving, accepted designs meet c ≤ c* and λ1 ≥ λ* on both grids; compliance binds in every accepted default):

| Part | cshell (default) | dshell per-region walls (rw2_default) | uniform shell (dshell rw_uniform / cshell uniformwall2) |
|---|---|---|---|
| Cantilever | 6.85 % | solid kept (best needs +0.3–0.5 % mass) | solid kept / solid kept |
| L-bracket | 10.67 % | 3.98 % | 3.44 % / 3.2 % |
| MBB | 19.10 % | 5.46 % (28 regions, walls 1.2–2.53 mm) | solid kept / solid kept |

Report: `docs/cshell/reports/lightweight_requirements.html` (96/96 part-runs; job 9408208). All suites pass on the merged head (cshell CPU 9401782, GPU 9401783; dshell 9402027 + 9404669).

**Ready to merge:** `study/lightweight-requirements` → main, after PR #4 (`worktree-cshell-lightweight`, which this branch contains). Your call; not done.

**Kept:** run outputs `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/runs_{cshell,dshell}/LWR*`; snapshots `/projects/.../shell-lightweighting/snapshots/` (job provenance); report geometry cache `/projects/.../shell-lightweighting/report_cache/`.

**Deleted (Owen's OK, 2026-12-14):** run dirs runs_dshell/LWR/rw_{default,jointk08,jointk32,minreg0001,minreg0004} (k = 0 defect; their numbers are recorded above), runs_cshell/LWR/uniformwall (d = 0, infeasible), uniformwall2_ext459b313, runs_cshell/LWR_guard, LWR_step_test (~8 GB). Worktrees and branches are deleted after the merge.
**Previously listed for deletion:** worktrees `/projects/b6bl/owenpeckham.b6bl/home_data/worktrees/shell-lightweighting-{dshell,cshell-abl,creport,dreport,dwalls}` and their branches `study/lwr-{dshell,cshell-ablation,cshell-report,dshell-report,dshell-walls}` (all merged); superseded run dirs `runs_dshell/LWR/rw_{default,jointk08,jointk32,minreg0001,minreg0004}` (k = 0 defect; kept as a record unless you say otherwise), `runs_cshell/LWR/uniformwall` and `uniformwall2_ext459b313`; guard/test outputs `runs_cshell/LWR_guard`, `LWR_step_test`.

**Open questions for Owen:** (1) mode tag: the cross-section-distortion rule (D_crit 0.3, dshell/modetag.py) is implemented; it fits ONE rigid motion per joint, so joint bending reads as distortion — the dshell L-bracket final's modes 1–2 are 'local' (D 0.48, 0.30) but would be global with per-slice joint fits (D 0.19), and the coarse tiny-case solid's modes 2–3 read 'local'. Keep per-region joint fits, or fit joints per skeleton slice?; (2) merge order and timing; (3) whether to run the Abaqus re-analysis of the exported finals with the thesis BCs (FUTURE_WORK item 1); (4) dshell finer segmentation of long struts (the Cantilever is at break-even).
