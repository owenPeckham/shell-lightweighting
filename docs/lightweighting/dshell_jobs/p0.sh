#!/bin/bash
# LWR P0 (dshell): test_basic on aarch64, constant_mass goldens (B3 twice = determinism; L-bracket FE 0.8 timed),
# L-bracket solid + 1 design at FE 0.4 mm (grid.fe_factor=1) timed. Submit from the worktree root.
#SBATCH --job-name=lwr_p0_dshell
#SBATCH --cpus-per-task=72
#SBATCH --mem=96G
#SBATCH --time=01:30:00
#SBATCH --output=logs/%x_%j.out
set -uo pipefail
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
O=runs_dshell/LWR_P0; mkdir -p $O
echo "== test_basic"; python -m pytest -q tests/dshell/test_basic.py 2>&1 | tail -3
echo "== golden B3 x2"
python -m dshell run tests/dshell/golden/b3_column_cm.json > $O/b3_a.log 2>&1
python -m dshell run tests/dshell/golden/b3_column_cm.json --set name=B3_column_cm_rep > $O/b3_b.log 2>&1
python tests/dshell/compare_runs.py runs_dshell/LWR_golden/B3_column_cm runs_dshell/LWR_golden/B3_column_cm_rep
echo "== L-bracket FE 0.8 (golden, timed) and FE 0.4 (solid + 1 design, timed), in parallel"
/usr/bin/time -v python -m dshell run tests/dshell/golden/l_bracket_cm.json > $O/lb08.log 2>&1 &
/usr/bin/time -v python -m dshell run examples/dshell/l_bracket.json --set name=L-bracket_fe04 output_dir=$PWD/$O \
   grid.fe_factor=1 search.max_fe_evaluations=1 report.enabled=false > $O/lb04.log 2>&1 &
wait
for f in lb08 lb04; do echo "-- $f"; grep -E "FE:|baseline:|Elapsed|Maximum resident|done in" $O/$f.log; done
