#!/bin/bash
# S2/S3 Abaqus job (copy of chapter4 a5/run_abq.sh with this study's paths): solve, then extract res/field npz in the
# same allocation (the solver has released its tokens before abaqus python runs, so the job never holds more than
# its core-count tokens).  sbatch --array=0-N%K --cpus-per-task=C run_abq.sh <list>   (list: tag per line)
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=8
#SBATCH --mem=40G
#SBATCH --time=02:00:00
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%A_%a.out
set -u
LIST=$1; S=${LW_CODE:?set LW_CODE to the code snapshot (driver.sh does)}; V=$S/vendor_ch4/a5; B=/user/work/ub19899/shell-lightweighting/abaqus_fd
JOB=$(sed -n "$((SLURM_ARRAY_TASK_ID+1))p" $LIST | awk '{print $1}'); DIR=$B/runs/$JOB; cd $DIR
module purge >/dev/null 2>&1; module load apps/abaqus/2023-1
export TMPDIR=/user/work/ub19899/tmp/$SLURM_JOB_ID; mkdir -p $TMPDIR; trap 'rm -rf $TMPDIR' EXIT
echo "job $JOB on $(hostname) cpus $SLURM_CPUS_PER_TASK mem $SLURM_MEM_PER_NODE start $(date)"
rm -f $JOB.lck ABQ_OK; T0=$(date +%s)
# D9 (Cantilever / L-bracket Buckle first) and D10 (Lanczos lambda >= 1) applied to every deck before solving
RIKS=0; grep -q "^\*Static, riks" $JOB.inp && RIKS=1
BK1=0; [ $RIKS = 0 ] && ! grep -q "^\*Step, name=Static" $JOB.inp && BK1=1   # D19 Buckle-only rerun: no Static fields
[ $RIKS = 0 ] && python3 $S/redeck.py $DIR $JOB   # D9 + D10, every linear deck
/user/work/ub19899/Chapter_4/requirements/a5/env/bin/python $S/fixed_load.py $JOB.inp || { echo "fixed_load failed"; exit 3; }   # D21: fixed-direction pad load (Owen, 15 and 17 Dec)
grep -qi "^\*dsload" $JOB.inp && { echo "pressure left in the deck"; exit 3; }
abaqus job=$JOB input=$JOB.inp cpus=$SLURM_CPUS_PER_TASK mp_mode=threads scratch=$TMPDIR \
  memory="$((SLURM_MEM_PER_NODE*85/100))mb" interactive ask_delete=OFF > $JOB.solve.log 2>&1
echo "solver exit $? wall $(( $(date +%s)-T0 )) s $(date)"; tail -3 $JOB.sta 2>/dev/null; grep -c "\*\*\*ERROR" $JOB.dat 2>/dev/null
grep "WALLCLOCK\|MEMORY PEAK\|THE ANALYSIS HAS\|MINIMUM MEMORY" $JOB.msg $JOB.dat $JOB.sta 2>/dev/null | tail -4
abaqus python $V/vendor/extract_v2.py $JOB > $JOB.extract.log 2>&1; tail -2 $JOB.extract.log | cut -c1-300
[ $RIKS = 0 ] && [ $BK1 = 0 ] && { abaqus python $V/vendor/export_field.py $JOB.odb ${JOB}_field.npz Static > $JOB.field.log 2>&1; tail -2 $JOB.field.log | cut -c1-300; }
if [ $RIKS = 1 ]; then  # Riks: a run that stops at its increment limit still gives a load path; riks_post judges it
  [ -s ${JOB}_res.npz ] && [ $(grep -cE "^ +1 +[0-9]+ +1 " $JOB.sta) -ge 3 ] && touch ABQ_OK && echo "ABQ_OK (riks) $(tail -1 $JOB.sta)"
elif [ $BK1 = 1 ]; then
  grep -q "COMPLETED SUCCESSFULLY" $JOB.sta && [ -s ${JOB}_res.npz ] && touch ABQ_OK && echo "ABQ_OK (buckle only) $(date) wall $(( $(date +%s)-T0 )) s"
else
grep -q "COMPLETED SUCCESSFULLY" $JOB.sta && ls -la ${JOB}_res.npz ${JOB}_field.npz && touch ABQ_OK && echo "ABQ_OK $(date) wall $(( $(date +%s)-T0 )) s"
fi
