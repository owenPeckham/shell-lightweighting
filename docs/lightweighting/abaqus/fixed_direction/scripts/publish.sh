#!/bin/bash
# publish.sh <message> -- copy results, report and scripts of the fixed-direction run into the study branch, commit and push (never main)
F=/user/work/ub19899/shell-lightweighting/abaqus_fd; R=/user/work/ub19899/worktrees/shell-lightweighting/abaqus-reanalysis; D=$R/docs/lightweighting/abaqus/fixed_direction
command -v git >/dev/null && git --version >/dev/null 2>&1 || module load git/2.45.1-pqk5; GH=/user/home/ub19899/.local/bin/gh; U=https://github.com/owenPeckham/shell-lightweighting.git
[ "$(git -C $R branch --show-current)" = study/abaqus-reanalysis ] || { echo "wrong branch"; exit 1; }
mkdir -p $D/scripts; cp $F/pkg/results.csv $F/pkg/report.html $F/STATUS.md $D/ 2>/dev/null; cp $F/STUDY_DONE $D/STUDY_DONE.txt 2>/dev/null
cp $F/pkg/scripts/{feeder.py,feeder_job.sh,driver.sh,run_abq.sh,run_post.sh,run_mesh.sh,collect.py,report.py,lw_riks.py,fixed_load.py,d13_feet.py,reg_mbb_feet0p8.json,designs.tsv,publish.sh} $D/scripts/
cd $R && git add docs/lightweighting/abaqus/fixed_direction && { git diff --cached --quiet || git commit -q -m "$1" -m "Co-Authored-By: Claude Opus 5.5 <noreply@anthropic.com>"; }
git -c credential.helper= -c "credential.helper=!$GH auth git-credential" push -q $U HEAD:study/abaqus-reanalysis && echo "pushed $(git rev-parse --short HEAD)"
