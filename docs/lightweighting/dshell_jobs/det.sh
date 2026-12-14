#!/bin/bash
# Determinism probe: B3 constant_mass golden twice with 1 BLAS/OpenMP thread (run from the pre-change commit d66c538 checkout in $1).
#SBATCH --job-name=lwr_det
#SBATCH --cpus-per-task=72
#SBATCH --mem=16G
#SBATCH --time=00:15:00
#SBATCH --output=logs/%x_%j.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
export OMP_NUM_THREADS=1 OPENBLAS_NUM_THREADS=1 MKL_NUM_THREADS=1
SRC=${1:-.}
for n in t1a t1b; do (cd $SRC && python -m dshell run $OLDPWD/tests/dshell/golden/b3_column_cm.json --set name=B3_cm_$n output_dir=$OLDPWD/runs_dshell/LWR_golden > /dev/null 2>&1); done
python tests/dshell/compare_runs.py runs_dshell/LWR_golden/B3_cm_t1a runs_dshell/LWR_golden/B3_cm_t1b | head -5
