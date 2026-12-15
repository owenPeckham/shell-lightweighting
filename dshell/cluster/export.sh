#!/bin/bash
# Watertight re-export (python -m dshell export) of finished lightweight run directories, one directory per array task.
# Rewrites final_design.stl (old one kept once as final_design_raw.stl), final_design.step and the `final mesh` block
# of run_info/summary.json. From the repo/worktree (or snapshot) root:
#   printf '%s\n' /path/runs_dshell/LWR/rw2_default/MBB ... > logs/export_dirs.txt
#   sbatch --array=0-$(( $(wc -l < logs/export_dirs.txt) - 1 ))%4 dshell/cluster/export.sh logs/export_dirs.txt
# A task exits 2 if a mesh or STEP check fails (the files are still written).
#SBATCH --job-name=dshell_export
#SBATCH --cpus-per-task=72
#SBATCH --mem=32G
#SBATCH --time=01:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
D=$(sed -n "$(( ${SLURM_ARRAY_TASK_ID:-0} + 1 ))p" "$1")
[ -n "$D" ] && [ -f "$D/run_info.json" ] || { echo "no run directory for task ${SLURM_ARRAY_TASK_ID:-0}: '$D'"; exit 1; }
echo "[dshell export.sh] $(hostname) dir=$D cpus=${SLURM_CPUS_PER_TASK:-?}"
/usr/bin/time -v python -m dshell export "$D" "${@:2}"
