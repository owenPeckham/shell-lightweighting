#!/bin/bash
# D13 backfill job (python only, no licence): one line "tag part" per array task -> <tag>_sigma_D1.json
#SBATCH --account=eeme036104
#SBATCH --partition=short
#SBATCH --cpus-per-task=2
#SBATCH --mem=16G
#SBATCH --time=01:00:00
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%A_%a.out
set -u
LIST=$1; S=${LW_CODE:?}; R=/user/work/ub19899/shell-lightweighting/abaqus/runs
read T P <<< "$(sed -n "$((SLURM_ARRAY_TASK_ID+1))p" $LIST)"
/user/work/ub19899/Chapter_4/requirements/a5/env/bin/python -u $S/d13_sigma.py $R/$T $T --part $P 2>&1 | grep "^D13" | cut -c1-300
