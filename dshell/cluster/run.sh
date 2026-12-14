#!/bin/bash
# One dshell run on one CPU socket (dshell is CPU-only: scipy/pyamg). Submit from the repo/worktree root:
#   sbatch [--mem=..] [--time=..] dshell/cluster/run.sh <cfg.json> [--set key=value ...]
# Parts as an array (one config per task):  sbatch --array=0-2%3 dshell/cluster/run.sh cfgA.json cfgB.json cfgC.json
# (with --array each task runs the config indexed by SLURM_ARRAY_TASK_ID; any --set args after the configs apply to all).
# Peak memory and wall time are reported by /usr/bin/time -v at the end of the log.
#SBATCH --job-name=dshell_run
#SBATCH --cpus-per-task=72
#SBATCH --mem=48G
#SBATCH --time=03:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -euo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
CFGS=(); while [ $# -gt 0 ] && [ "$1" != "--set" ]; do CFGS+=("$1"); shift; done
CFG=${CFGS[${SLURM_ARRAY_TASK_ID:-0}]}
echo "[dshell run.sh] $(hostname) cfg=$CFG args=$* cpus=${SLURM_CPUS_PER_TASK:-?} commit=$(git rev-parse --short HEAD)"
/usr/bin/time -v python -m dshell run "$CFG" "$@"
