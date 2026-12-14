#!/bin/bash
# S0 only (validation of the surface; no mesh): one line of a task list "tag part src scale [summary [ref]]".
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --nodes=1
#SBATCH --cpus-per-task=2
#SBATCH --mem=24G
#SBATCH --time=00:30:00
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%A_%a.out
set -u
LIST=$1; S=${LW_CODE:?set LW_CODE to the code snapshot (driver.sh does)}; B=/user/work/ub19899/shell-lightweighting/abaqus
read TAG PART SRC SCALE SUMMARY REF <<< "$(sed -n "$((SLURM_ARRAY_TASK_ID+1))p" $LIST)"
OUT=$B/runs/$TAG; mkdir -p $OUT
$B/venv/bin/python -u $S/lw_mesh.py "$SRC" --part $PART --job $TAG --outdir $OUT --check-only ${SUMMARY:+--summary $SUMMARY} \
  ${REF:+--ref $REF} > $OUT/s0.log 2>&1; RC=$?
cut -c1-900 $OUT/s0.log | tail -2; echo "rc $RC"; [ $RC = 0 ] && touch $OUT/S0_OK
