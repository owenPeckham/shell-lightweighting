#!/bin/bash
# Study run matrix (PLAN §11 A3), dshell rows: one array task per row of a run table (CSV: name,part,overrides).
#   sbatch --array=<rows>%N docs/lightweighting/scripts/lwr_dshell_array.sh docs/lightweighting/runs_dshell.csv
# Output: runs_dshell/LWR/<name>/<Part>/ (search, 0.4 mm check, export, report; history.csv, run_info.json).
#SBATCH --job-name=lwr_dshell
#SBATCH --cpus-per-task=72
#SBATCH --mem=32G
#SBATCH --time=04:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
TABLE=${1:?run table}
ROW=$(python - "$TABLE" "$SLURM_ARRAY_TASK_ID" <<'PY'
import csv, sys
r = list(csv.DictReader(open(sys.argv[1])))[int(sys.argv[2]) - 1]
print(r["name"]); print(r["part"]); print(r.get("overrides") or "")
PY
)
NAME=$(sed -n 1p <<<"$ROW"); PART=$(sed -n 2p <<<"$ROW"); OVR=$(sed -n 3p <<<"$ROW")
declare -A P=([cantilever]=Cantilever [l_bracket]=L-bracket [mbb]=MBB)
echo "[lwr] task $SLURM_ARRAY_TASK_ID: $NAME part $PART overrides: $OVR  commit $(cat COMMIT 2>/dev/null)"
eval "set -- $OVR"
/usr/bin/time -v python -m dshell run "examples/dshell/$PART.json" --out "$PWD/runs_dshell/LWR/$NAME/${P[$PART]}" \
  ${1:+--set "$@"}
