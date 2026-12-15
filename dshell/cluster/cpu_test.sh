#!/bin/bash
# dshell tests on one CPU socket. Usage (from the repo/worktree root): sbatch dshell/cluster/cpu_test.sh [pytest args]
#SBATCH --job-name=dshell_cpu_test
#SBATCH --cpus-per-task=72
#SBATCH --mem=16G
#SBATCH --time=01:00:00   # full suite ~38 min with the per-region-wall tests (2026-12-14)
#SBATCH --output=logs/%x_%j.out
set -euo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
python -m pytest -q "${@:-tests/dshell}"
