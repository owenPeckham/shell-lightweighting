#!/bin/bash
# A5 Abaqus job: solve <dir>/<job>.inp, then extract (vendor/extract_v2.py -> <job>_res.npz) and the stress field
# (vendor/export_field.py -> <job>_field.npz).  ALWAYS submit with --hold and a name starting abq_a5_ (licence
# governor, decision D8); never release it yourself.
# usage: sbatch --hold --job-name=abq_a5_<tag> [--mem/--time] run_abq.sh <dir> <job>
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=8
#SBATCH --mem=40G
#SBATCH --time=02:00:00
#SBATCH --output=/user/home/ub19899/Chapter_4/requirements/logs/%x_%j.out
set -u
DIR=$1; JOB=$2; A5=/user/home/ub19899/Chapter_4/requirements/scripts/a5
cd $DIR
module purge >/dev/null 2>&1; module load apps/abaqus/2023-1
export TMPDIR=/user/work/ub19899/tmp/$SLURM_JOB_ID; mkdir -p $TMPDIR; trap 'rm -rf $TMPDIR' EXIT
echo "job $JOB on $(hostname) cpus $SLURM_CPUS_PER_TASK mem $SLURM_MEM_PER_NODE start $(date)"
rm -f $JOB.lck
abaqus job=$JOB input=$JOB.inp cpus=$SLURM_CPUS_PER_TASK mp_mode=threads scratch=$TMPDIR \
  memory="$((SLURM_MEM_PER_NODE*85/100))mb" interactive ask_delete=OFF > $JOB.solve.log 2>&1
echo "solver exit $? $(date)"; tail -3 $JOB.sta 2>/dev/null; grep -c "\*\*\*ERROR" $JOB.dat 2>/dev/null
grep "WALLCLOCK\|MEMORY PEAK\|THE ANALYSIS HAS" $JOB.msg $JOB.sta 2>/dev/null | tail -3
abaqus python $A5/vendor/extract_v2.py $JOB > $JOB.extract.log 2>&1; tail -2 $JOB.extract.log | cut -c1-300
abaqus python $A5/vendor/export_field.py $JOB.odb ${JOB}_field.npz Static > $JOB.field.log 2>&1; tail -2 $JOB.field.log | cut -c1-300
ls -la ${JOB}_res.npz ${JOB}_field.npz && echo "ABQ_OK $(date)"
