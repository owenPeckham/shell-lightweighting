#!/bin/bash
# feeder_job.sh -- run feeder.py as a Slurm job (1 core, no Abaqus) and resubmit itself before the time limit, so the
# pipeline keeps filling the licence cap without a Claude session.  Submit:  sbatch feeder_job.sh   (from anywhere)
# Stop: touch /user/work/ub19899/shell-lightweighting/abaqus/STOP (the running feeder exits within one cycle and does
# not resubmit).  Only one feeder at a time: a second one exits at once.
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=1
#SBATCH --mem=2G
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
$B/venv/bin/python -u $S/feeder.py --interval 300 --until $UNTIL
RC=$?
echo "feeder rc $RC $(date)"
if [ $RC = 3 ] && [ ! -e $B/STOP ]; then
  J=$(sbatch --parsable --dependency=afterany:$SLURM_JOB_ID $S/feeder_job.sh); echo "resubmitted as $J"
  echo "$(date -Is) feeder job $SLURM_JOB_ID -> resubmitted $J" >> $B/feeder.log
fi
