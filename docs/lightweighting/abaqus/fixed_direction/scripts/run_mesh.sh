#!/bin/bash
# S1 mesh job (CPU, no licence): one line of a task list "tag part src scale [summary]" per array task.
# sbatch --array=0-N%K run_mesh.sh <list>
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=8
#SBATCH --mem=48G
#SBATCH --time=03:00:00
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%A_%a.out
set -u
LIST=$1; S=${LW_CODE:?set LW_CODE to the code snapshot (driver.sh does)}; B=/user/work/ub19899/shell-lightweighting/abaqus_fd
read TAG PART SRC SCALE SUMMARY REF <<< "$(sed -n "$((SLURM_ARRAY_TASK_ID+1))p" $LIST)"
OUT=$B/runs/$TAG; mkdir -p $OUT; cd $OUT   # fTetWild writes debug STLs (__*.stl) into the cwd
export OMP_NUM_THREADS=$SLURM_CPUS_PER_TASK
echo "mesh $TAG $PART scale $SCALE src $SRC on $(hostname) $(date) code $(basename $S)"
/usr/bin/time -v $B/venv/bin/python -u $S/lw_mesh.py "$SRC" --part $PART --job $TAG --outdir $OUT --scale $SCALE \
   ${SUMMARY:+--summary $SUMMARY} ${REF:+--ref $REF} ${MESH_ARGS:-} > $OUT/mesh.log 2>&1
RC=$?; grep -E "^(S0|size field|tetwild|DONE)" $OUT/mesh.log | cut -c1-700; grep -E "Maximum resident|Elapsed" $OUT/mesh.log
echo "rc $RC $(date)"; [ $RC = 0 ] && touch $OUT/MESH_OK
