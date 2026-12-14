#!/bin/bash
# P3 test job: all dshell tests + constant_mass guard on the full L-bracket (rtol 1e-6 vs the pre-change golden).
#SBATCH --job-name=lwr_p3_tests
#SBATCH --cpus-per-task=72
#SBATCH --mem=24G
#SBATCH --time=01:00:00
#SBATCH --output=logs/%x_%j.out
set -uo pipefail
mkdir -p runs_dshell/LWR_tests
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
python -m pytest -q -s tests/dshell > runs_dshell/LWR_tests/pytest.log 2>&1; tail -40 runs_dshell/LWR_tests/pytest.log
echo "== L-bracket constant_mass guard"
python -m dshell run tests/dshell/golden/l_bracket_cm.json --out runs_dshell/LWR_tests/L-bracket_cm_new > runs_dshell/LWR_tests/lb_cm_new.log 2>&1
python tests/dshell/compare_runs.py runs_dshell/LWR_golden/L-bracket_cm runs_dshell/LWR_tests/L-bracket_cm_new --rtol 1e-6
python tests/dshell/compare_runs.py runs_dshell/LWR_golden/L-bracket_cm runs_dshell/LWR_tests/L-bracket_cm_new | head -3
