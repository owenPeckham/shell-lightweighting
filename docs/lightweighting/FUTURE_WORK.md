# Future work: lightweighting at the thesis requirements (dshell + cshell)

Scope of this survey: what the study's runs, checks and agents' hand-overs exposed (2026-12-14). Not surveyed: the Abaqus re-analysis, x86_64 behaviour, or multi-load cases.

## Ranked items
| # | Item | Benefit | Effort (S/M/L) | Evidence |
|---|---|---|---|---|
| 1 | Abaqus re-analysis of the exported finals (STL/STEP) with the thesis BCs (kinematic coupling, MBB floor contact) | Closes the loop: are c ≤ c₀ and λ₁ ≥ λ₁,₀ still met under the real BCs? The MBB solid differs by +36 % in c and −39 % in λ₁ between the tool BCs and Abaqus | M | [measured] BC gap from the solid references |
| 2 | Decide the global/local mode-tag definition (per-region normalisation, or a cross-section-distortion measure, THEORY §4.4(c)) | The current rule tags shell strut-bows "local" (L-bracket E_v/V_v 1.7–2.2) | S | [measured] dshell modes.json |
| 3 | Watertight dshell final meshes and closed STEP solids | Needed for item 1 with dshell designs | S–M | [measured] the L-bracket final is not watertight |
| 4 | Absolute requirements from Abaqus (`requirements.c_star_Nmm`, `lambda_star`) with BC-calibrated tool models | Makes c\*/λ\* the thesis's Abaqus values rather than each tool's own solid | M | [estimate] |
| 5 | Chapter 8: DfAM switched on feature by feature (t_min, wall bias, v_min, escape holes) | Attributes the DfAM cost (2.4 → 6.8 % Cantilever, 14.9 → 19.1 % MBB) to individual features | M (≈ 12 GPU runs) | [measured] dfamon vs default |
| 6 | Filter radius below 2 mm and taper 0 as defaults? | Savings rise as the filter radius falls (MBB 17.4 / 19.1 / 20.1 % at 4.5 / 3 / 2 mm) and as the taper shortens; check printability and convergence first | S | [measured] filt20/filt45, taper runs |
| 7 | dshell per-class walls or more region states | dshell keeps the solid on Cantilever/MBB because it has one wall and full interior removal; more freedom might close part of the gap to cshell | M–L | [measured] equal-mass argument |
| 8 | Test both tools on x86_64 | Machine-independence requirement | S | [unverified] |
| 9 | Speed up cshell modes extraction (MBB eig_tol 1e-5 hit maxiter; 20–40 min per run) | Shorter finalise | S | [measured] regen jobs 9390390 |

## Considered and rejected
| Item | Why rejected |
|---|---|
| `design.uniform_wall` with d = 0 (inward-only) | Infeasible by physics: removing material always raises compliance, so c ≤ c₀/1.02 cannot be met. Replaced by two scalars (d_u, a_u) |
| Margin m = 0 | Rejected on all three parts: the optimiser sits at c/c\* = 1.000 and the shifted grid reads 1.001. m = 0.02 is needed |
| Doubling the iteration caps | No change (6.8 / 10.7 / 19.1 %): the default schedule has converged |
| Phase-B-only continuation | Same savings at about twice the run time |

## Gaps in this survey
- No Abaqus or body-fitted re-analysis of the final designs.
- Each configuration was run once (deterministic optimiser, but GPU atomics give ~1e-7 run-to-run noise); no seed study.
- Linear elastic, small-strain voxel FE only; no plasticity, contact or imperfections.
