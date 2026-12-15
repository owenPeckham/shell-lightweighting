#!/bin/bash
# Study run matrix (PLAN §11 A3), cshell rows: one array task per row of a run table (CSV: name,part,overrides).
#   sbatch --array=<rows>%N docs/lightweighting/scripts/lwr_cshell_array.sh docs/lightweighting/runs_cshell.csv
# Row r = task id (1-based, header excluded). Output: runs_cshell/LWR/<name>/<Part>/ (optimise + finalise, one job).
#SBATCH --job-name=lwr_cshell
#SBATCH --gpus=1
#SBATCH --time=02:00:00
#SBATCH --output=logs/%x_%A_%a.out
set -uo pipefail
source cshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
TABLE=${1:?run table}
ROW=$(python - "$TABLE" "$SLURM_ARRAY_TASK_ID" <<'PY'
import csv, sys
rows = list(csv.DictReader(open(sys.argv[1])))
r = rows[int(sys.argv[2]) - 1]
print(r["name"]); print(r["part"]); print(r.get("overrides") or "")
PY
)
NAME=$(sed -n 1p <<<"$ROW"); PART=$(sed -n 2p <<<"$ROW"); OVR=$(sed -n 3p <<<"$ROW")
echo "[lwr] task $SLURM_ARRAY_TASK_ID: $NAME part $PART overrides: $OVR  commit $(cat COMMIT 2>/dev/null)"
nvidia-smi --query-gpu=name,memory.total --format=csv,noheader
eval "set -- $OVR"
/usr/bin/time -v python -m cshell run "examples/cshell/$PART.json" --max-hours 1.6 \
  --set "output_dir=$PWD/runs_cshell/LWR/$NAME" "$@"
