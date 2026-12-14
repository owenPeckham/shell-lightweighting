#!/bin/bash
# P1: c0 and lambda1_0 of the 3 solids at FE 0.8 and 0.4 mm. sbatch --array=0-2%3 docs/lightweighting/dshell_jobs/p1_ref.sh
#SBATCH --job-name=lwr_p1_ref
#SBATCH --cpus-per-task=72
#SBATCH --mem=40G
#SBATCH --time=02:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
P=(cantilever l_bracket mbb); N=(Cantilever L-bracket MBB)
i=${SLURM_ARRAY_TASK_ID:-0}
/usr/bin/time -v python -m dshell reference examples/dshell/${P[$i]}.json --out runs_dshell/LWR_P1_ref/${N[$i]} --set report.enabled=false
