#!/bin/bash
# Rebuild buckling modes (python -m dshell modes) and the report of finished lightweight run directories, one directory
# per array task. Idempotent: `modes` skips a directory whose modes.json/.npz exist; the report is rewritten.
# From the repo/worktree (or snapshot) root:
#   find "$PWD/runs_dshell/LWR" -name summary.json -printf '%h\n' | sort > logs/modes_dirs.txt
#   sbatch --array=0-$(( $(wc -l < logs/modes_dirs.txt) - 1 ))%8 [--mem=..] [--time=..] dshell/cluster/modes_report.sh logs/modes_dirs.txt
# Extra arguments after the list file go to `modes` (--force recomputes existing modes.json).
# A task exits 2 if lambda1 from `modes` disagrees with the run's by more than 1e-3 (relative); the report is still written.
#SBATCH --job-name=dshell_modes
#SBATCH --cpus-per-task=72
#SBATCH --mem=24G
#SBATCH --time=01:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
D=$(sed -n "$(( ${SLURM_ARRAY_TASK_ID:-0} + 1 ))p" "$1")
[ -n "$D" ] && [ -f "$D/run_info.json" ] || { echo "no run directory for task ${SLURM_ARRAY_TASK_ID:-0}: '$D'"; exit 1; }
echo "[dshell modes_report.sh] $(hostname) dir=$D cpus=${SLURM_CPUS_PER_TASK:-?}"
/usr/bin/time -v python -m dshell modes "$D" "${@:2}"; rc=$?   # e.g. --force after the list file
python -m dshell report "$D" || rc=1
exit $rc
