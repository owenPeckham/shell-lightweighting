#!/bin/bash
# Regenerate the buckling modes (modes.npz, modes.json) and report.pdf (+ plots/) of finished cshell runs: one array task
# per run directory that has summary.json. Nothing else in the run directories is written. Idempotent and rerunnable:
# a run whose modes.json (current schema) is newer than its summary.json and passed the λ1 check is not re-extracted (REGEN_FORCE=1
# re-extracts); the report is always rebuilt.
#
# Submit on the login node from the checkout to run (e.g. a git-archive snapshot), throttle N (default 4):
#   bash cshell/cluster/regen_modes.sh <runs_root> [N]        e.g. runs_cshell/LWR   (run dirs = <root>/*/* or <root>/*)
# Each task: python -m cshell modes <run_dir>; python -m cshell report <run_dir>. Exit 4 = λ1 check failed (modes.json).
# Distortion tag: export CSHELL_MODETAG_SEG=<dshell run dir root holding <Part>/arrays.npz> before submitting (passed
# through --export=ALL); without it the former energy tag is used. A list file instead of <runs_root> (one run dir per
# line) selects runs: bash cshell/cluster/regen_modes.sh <list.txt> [N].
#SBATCH --job-name=cshell_regen_modes
#SBATCH --gpus=1
#SBATCH --mem=90G
#SBATCH --time=01:15:00
#SBATCH --output=logs/%x_%A_%a.out
if [ -z "${SLURM_ARRAY_TASK_ID:-}" ]; then
    root=${1:?usage: regen_modes.sh <runs_root> [throttle]}; N=${2:-4}
    mkdir -p logs
    list=$PWD/logs/regen_modes_$(date +%Y%m%d_%H%M%S).txt
    if [ -f "$root" ]; then cp "$root" "$list"
    else find "$(readlink -f "$root")" -mindepth 2 -maxdepth 3 -name summary.json -printf '%h\n' | sort > "$list"; fi
    n=$(wc -l < "$list")
    [ "$n" -gt 0 ] || { echo "no run directories with summary.json under $root"; exit 1; }
    echo "$n run directories -> $list"
    sbatch --array=0-$((n - 1))%"$N" --export=ALL,REGEN_LIST="$list",REGEN_FORCE="${REGEN_FORCE:-0}" "$0"
    exit $?
fi
set -uo pipefail
source cshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
d=$(sed -n "$((SLURM_ARRAY_TASK_ID + 1))p" "$REGEN_LIST")
echo "run dir: $d   commit: $(cat COMMIT 2>/dev/null || git rev-parse --short HEAD 2>/dev/null)"
nvidia-smi --query-gpu=name,memory.total --format=csv,noheader
rc=0
fresh=$(python - "$d" <<'EOF'
import json, os, sys
d = sys.argv[1]
m, s = os.path.join(d, "modes.json"), os.path.join(d, "summary.json")
try:
    ok = (os.path.getmtime(m) > os.path.getmtime(s) and os.path.exists(os.path.join(d, "modes.npz"))
          and json.load(open(m))["check"]["consistent"] is True
          and json.load(open(m)).get("schema") == "cshell.modes/3")      # current tag rule
except Exception:
    ok = False
print(int(ok))
EOF
)
if [ "$fresh" = 1 ] && [ "${REGEN_FORCE:-0}" != 1 ]; then
    echo "modes.json up to date: modes skipped"
else
    python -m cshell modes "$d"; rc=$?
fi
python -m cshell report "$d"; rr=$?
[ "$rc" -ne 0 ] && exit "$rc"
exit "$rr"
