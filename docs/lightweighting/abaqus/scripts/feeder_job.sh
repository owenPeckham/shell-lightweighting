#!/bin/bash
# feeder_job.sh -- run feeder.py as a Slurm job (1 core, no Abaqus) and resubmit itself before the time limit, so the
# pipeline keeps filling the licence cap without a Claude session.  Submit:  sbatch feeder_job.sh   (from anywhere)
# Stop: touch /user/work/ub19899/shell-lightweighting/abaqus/STOP (the running feeder exits within one cycle and does
# not resubmit).  Only one feeder at a time: a second one exits at once.
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=1
#SBATCH --mem=12G   # regate.py loads 4 M-face STLs (2 GB failed)
#SBATCH --time=3-00:00:00
#SBATCH --job-name=lw_feeder
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%j.out
set -u
W=/user/work/ub19899/worktrees/shell-lightweighting/abaqus-reanalysis; S=$W/docs/lightweighting/abaqus/scripts
B=/user/work/ub19899/shell-lightweighting/abaqus
others=$(squeue -u $USER -h -n lw_feeder -t R -o %A | grep -v "^${SLURM_JOB_ID}$" | wc -l)
[ "$others" -gt 0 ] && { echo "another lw_feeder is running: exit"; exit 0; }
[ -e $B/STOP ] && { echo "STOP file present: exit"; exit 0; }
cd $W
UNTIL=$(( $(date +%s) + 3*86400 - 3600 ))          # one hour before the 3-day limit
echo "feeder job $SLURM_JOB_ID on $(hostname) $(date), until $(date -d @$UNTIL)"
# Token shares (Owen, 15 Dec ~23:00 UTC): total over all Abaqus jobs 1,600; this study 1,156 until chapter4's prerun study
# writes ABAQUS_DONE (prerun + pf_* have 444), then 934 (pf_* Ch 5 MBB solves have 666). Replaces 800 / 578 / 467.
# TEMPORARY: from 07:00 GMT on 16 Dec 2026 back to 800 in total, this study 578, 467 after ABAQUS_DONE (Owen, 15 Dec,
# relayed by the generative-design issue 6 session); feeder.py --raise-until does it, also after a restart.
# The feeder pauses submissions while the university pool has < 15 % free.
$B/venv/bin/python -u $S/feeder.py --interval 300 --until $UNTIL --cap 1156 --total-cap 1600 \
  --raise-until $(date -u -d '2026-12-16 07:00' +%s) --base-cap 578 --base-total 800 --base-restore 467 \
  --restore-when /user/work/ub19899/Chapter_4/prerun/ABAQUS_DONE --restore-cap 934
RC=$?
echo "feeder rc $RC $(date)"
if [ $RC = 3 ] && [ ! -e $B/STOP ]; then
  J=$(sbatch --parsable --dependency=afterany:$SLURM_JOB_ID $S/feeder_job.sh); echo "resubmitted as $J"
  echo "$(date -Is) feeder job $SLURM_JOB_ID -> resubmitted $J" >> $B/feeder.log
fi
