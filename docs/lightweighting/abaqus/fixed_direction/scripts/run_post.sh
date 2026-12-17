#!/bin/bash
# S4 post job (python only, no licence): vendored chapter4 a5_post.py (c, lambda_1..10 with L5, mass, sigma*), then
# lw_post.py (E_v/V_v/BC mode tags, ratios).  sbatch --array=0-N%K run_post.sh <list>
#SBATCH --account=eeme036104
#SBATCH --nodes=1
#SBATCH --cpus-per-task=4
#SBATCH --mem=64G
#SBATCH --time=00:59:00
#SBATCH --partition=test
#SBATCH --output=/user/home/ub19899/shell-lightweighting/logs/%x_%A_%a.out
set -u
LIST=$1; S=${LW_CODE:?set LW_CODE to the code snapshot (driver.sh does)}; B=/user/work/ub19899/shell-lightweighting/abaqus_fd
read TAG PART SRC SCALE SUMMARY REF <<< "$(sed -n "$((SLURM_ARRAY_TASK_ID+1))p" $LIST)"
D=$B/runs/$TAG; PY=/user/work/ub19899/Chapter_4/requirements/a5/env/bin/python; export OMP_NUM_THREADS=$SLURM_CPUS_PER_TASK
echo "post $TAG on $(hostname) $(date)"; rm -f $D/POST_OK
if [[ $TAG == *_riks? ]]; then
  $B/venv/bin/python -u $S/riks_post.py $D $TAG > $D/post.log 2>&1 && touch $D/POST_OK; tail -1 $D/post.log | cut -c1-400; exit 0
fi
if [[ $TAG == *_bk1 ]]; then   # D19: eigenvalues and mode tags only; c and sigma-bar stay with the base row
  $B/venv/bin/python -u $S/lw_post.py $D $TAG --part $PART > $D/post.log 2>&1 && touch $D/POST_OK; tail -1 $D/post.log | cut -c1-400; exit 0
fi
LOFF=$($PY -c "import json;print(json.load(open(\"$D/${TAG}_mesh.json\")).get(\"lambda_offset\",1.0))"); $PY -u $S/vendor_ch4/a5/a5_post.py $D $TAG --part $PART --tag $TAG --source "$SRC" --lambda-offset $LOFF > $D/post.log 2>&1; RC=$?
tail -2 $D/post.log | cut -c1-600
[ $RC = 0 ] && { $PY -u $S/d13_feet.py $D $TAG --part $PART >> $D/post.log 2>&1 || RC=13; }   # D13 sigma-bar D = 1.0 mm
if [ -e $S/lw_post.py ]; then $B/venv/bin/python -u $S/lw_post.py $D $TAG --part $PART >> $D/post.log 2>&1; RC2=$?; else RC2=0; fi
tail -1 $D/post.log | cut -c1-400; echo "rc $RC $RC2 $(date)"; [ $RC = 0 ] && [ $RC2 = 0 ] && touch $D/POST_OK
