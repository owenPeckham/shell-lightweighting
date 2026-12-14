#!/bin/bash
# dshell tests on one CPU socket. Usage (from the repo/worktree root): sbatch dshell/cluster/cpu_test.sh [pytest args]
#SBATCH --job-name=dshell_cpu_test
#SBATCH --cpus-per-task=72
#SBATCH --mem=16G
#SBATCH --time=00:30:00
#SBATCH --output=logs/%x_%j.out
set -euo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
python -m pytest -q "${@:-tests/dshell}"
