# STATUS: lightweighting at the thesis requirements

**Updated:** 2026-12-14 · **Plan:** `docs/lightweighting/PLAN.md` (approved, Owen 2026-12-14) · **Branch:** `study/lightweight-requirements` · **Machine:** Isambard-AI (login41), `check_env.sh` OK
**State:** running

## Next (resume here)
1. dshell agent: P0 pilots → P1 buckling → P3 lightweight search on `study/lwr-dshell` (worktree `/projects/b6bl/owenpeckham.b6bl/home_data/worktrees/shell-lightweighting-dshell`); hand-over in `docs/lightweighting/dshell_HANDOVER.md` on that branch.
2. Main: P0 cshell goldens (weighted tiny case on `047a512`), then P2 cshell retarget (PLAN §3.4).
3. Then P4 cross-check, P5 production (6 jobs), P6 export/report.

## Decisions
- Plan approved; D1 1.2 mm resolution floor; D2–D4 Claude's recommendations (FE 0.8 opt / 0.4 check for dshell; adaptive-normalised p-norm λ₁ for cshell; κ_b = 1 in constraints); D5 σ_y = 36.6 MPa, σ_UTS = 48.3 MPa; D6–D8 as recommended (Owen, 2026-12-14).
- Slurm slot cap raised to **24 for this study** (Owen, 2026-12-14): dshell agent 8, main 16.

## Gates and code state
| Gate / piece | Commit | Evidence | Result |
|---|---|---|---|
| Plan | d66c538 | PLAN.md | approved |

## Jobs and agents in flight
| Job ID / agent | Snapshot commit | What | Submitted | Watcher → triggers |
|---|---|---|---|---|
| developer (dshell) | d66c538 → `study/lwr-dshell` | P0, P1, P3 dshell | 2026-12-14 | completion notification → merge, P4 |

## Results so far
Bulk outputs: `runs_cshell/LWR_*`, `runs_dshell/LWR_*` (symlinks to `/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/`).

## Pilot timings and budget used
| Case | Wall time | Resources | Slots used / cap |
|---|---|---|---|

## Known problems
- none yet
