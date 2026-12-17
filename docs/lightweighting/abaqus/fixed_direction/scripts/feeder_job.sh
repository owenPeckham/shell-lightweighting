#!/bin/bash
# feeder_job.sh -- run feeder.py as a Slurm job (1 core, no Abaqus) and resubmit itself before the time limit, so the
# pipeline keeps filling the licence cap without a Claude session.  Submit:  sbatch feeder_job.sh   (from anywhere)
# Stop: touch /user/work/ub19899/shell-lightweighting/abaqus_fd/STOP (the running feeder exits within one cycle and does
# not resubmit).  Only one feeder at a time: a second one exits at once.
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=1
#SBATCH --mem=3G
#SBATCH --time=3-00:00:00
#SBATCH --job-name=lw_feeder
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%j.out
set -u
B=/user/work/ub19899/shell-lightweighting/abaqus_fd; S=$B/pkg/scripts
others=$(squeue -u $USER -h -n lw_feeder -t R -o %A | grep -v "^${SLURM_JOB_ID}$" | wc -l)
[ "$others" -gt 0 ] && { echo "another lw_feeder is running: exit"; exit 0; }
[ -e $B/STOP ] || [ -e $B/STUDY_DONE ] && { echo "STOP or STUDY_DONE present: exit"; exit 0; }
for v in $(compgen -e | grep -E '^(SLURM_(CPUS|MEM|NTASKS|TRES)|SBATCH_)'); do unset $v; done
cd $B; UNTIL=$(( $(date +%s) + 3*86400 - 3600 )); echo "feeder job $SLURM_JOB_ID on $(hostname) $(date)"
$B/venv/bin/python -u $S/feeder.py --until $UNTIL; RC=$?; echo "feeder rc $RC $(date)"
$B/venv/bin/python $S/cleanup.py --delete
bash $S/publish.sh "Fixed-direction Abaqus results: $([ -e $B/STUDY_DONE ] && echo final || echo interim)"
# 3 = time limit: carry on in a new job; a crash: restart after 2 min, at most three times
N=$(cat $B/crashes 2>/dev/null || echo 0)
if [ $RC = 3 ]; then sbatch --dependency=afterany:$SLURM_JOB_ID $S/feeder_job.sh
elif [ $RC != 0 ] && [ $N -lt 3 ]; then echo $((N+1)) > $B/crashes; sbatch --dependency=afterany:$SLURM_JOB_ID --begin=now+2minutes $S/feeder_job.sh; fi
