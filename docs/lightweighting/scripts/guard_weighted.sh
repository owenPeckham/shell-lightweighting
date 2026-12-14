#!/bin/bash
# Regression guard (PLAN §4): short weighted B3 run, bitwise-deterministic FE. Submit from the checkout to test:
#   sbatch --job-name=lwr_guard <this> <out_name>      → runs_cshell/LWR_guard/<out_name>/B3_column/history.csv
#SBATCH --gpus=1
#SBATCH --mem=32G
#SBATCH --time=00:30:00
#SBATCH --output=logs/%x_%j.out
set -euo pipefail
source cshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
OUT=$PWD/runs_cshell/LWR_guard/${1:?out_name}
python -m cshell run examples/cshell/bench/B3_column.json --no-finalise --set \
  "output_dir=$OUT" 'objective.type="weighted"' 'grid.phases=[{"h_e":0.8,"h_g":0.2}]' \
  'growth.quantiles=[0.5,1.0]' 'growth.max_iters_per_step=5' 'growth.min_iters_per_step=2' \
  'fe.twogrid.deterministic="full"' \
  'manufacturing.t_min_mm=1.5' 'manufacturing.wall_bias_mm=0.2' 'manufacturing.void_min_mm=3.0' \
  'manufacturing.void_min_mm3=30.0'    # pre-study DfAM defaults, so old and new code see the same problem
