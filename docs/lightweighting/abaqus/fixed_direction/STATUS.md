# Chapter 5 Abaqus, fixed-direction loads (D21)

**Owen, 2026-12-17:** "I approve you taking control of the entirety of the rest of the chapter 5 Abaqus analysis process. Please submit the remaining jobs using the
correct load direction so that the chapter 5 Abaqus analysis will be finished." Licences: 800 tokens, up to 1,200 while university use is low (here: half of the pool free).

**D21.** The pad load is 200 N with a fixed direction (nodal forces equal to the old pressure's resultant on the same pad faces), in every run. The pressure runs turned with the
surface; they stay in `shell-lightweighting/abaqus/` and in commit 1830b29.

Root: `/user/work/ub19899/shell-lightweighting/abaqus_fd/` (runs, pkg/scripts, pkg/results.csv, pkg/report.html, feeder.log).

| Group | Runs |
|---|---|
| Linear (c, lambda_1, sigma-bar), two meshes | solids; cshell default and dfamon, Cantilever and L-bracket; uniform and dshell L-bracket; solid MBB with fixed feet |
| Support bounds min / max, s667 | solids, cshell default, uniform, dshell (12) |
| Riks table A (B, C by the D16 rule) | solids, cshell default, uniform, dshell: 6 |
| MBB shells with fixed feet | s667 in `channel_production_fixes/` (job pf_driver also reports them to generative-design issue 6); s1 mesh here for convergence |

Not included: Riks and support bounds for the MBB (D18), dshell L-bracket s444 (s1 and s667 already agree within 0.3 %).

**Unattended.** Slurm job `lw_feeder` does everything and resubmits itself. When nothing is left it writes `STUDY_DONE` (with any run that failed twice), and publish.sh commits and
pushes results.csv and report.html to `study/abaqus-reanalysis`, folder `docs/lightweighting/abaqus/fixed_direction/`. Stop: `touch STOP` in the root. Resume: `rm STOP; sbatch pkg/scripts/feeder_job.sh`.
Left for a person: read the report, the parked runs (if any), and compare with the pressure results; update the thesis.
