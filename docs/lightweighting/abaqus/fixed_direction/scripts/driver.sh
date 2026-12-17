#!/bin/bash
# driver.sh <stage> [cpus] -- idempotent: submits only the rows of designs.tsv whose stage marker is missing and that
# are not already queued.  Stages: mesh (S1, CPU) | abq (S2/S3, Abaqus, %N from the token budget) | post (S4, CPU).
# Jobs run from a git-archive snapshot of this directory at HEAD (code/<sha>). Prints the job id (or NONE).
# Env: DFAMON=1 includes the '#DFAMON ' rows; ONLY="regex" restricts tags; CAP (default 800) token cap; WAIT=1 adds --wait (for a background watcher).
set -u
S=$(dirname $(readlink -f $0)); B=/user/work/ub19899/shell-lightweighting/abaqus_fd; T=$S/designs.tsv
ST=$1; CPUS=${2:-8}; CAP=${CAP:-800}; ONLY=${ONLY:-.}
if command -v git >/dev/null 2>&1 && SHA=$(git -C $S rev-parse --short HEAD 2>/dev/null) && [ -n "$SHA" ]; then
  [ -n "$(git -C $S status --porcelain -- . ':!designs.tsv')" ] && { echo "uncommitted changes in scripts: commit first"; exit 2; }
  CODE=$B/code/$SHA; [ -d $CODE ] || { mkdir -p $CODE; git -C $S archive HEAD . | tar -x -C $CODE; }
  ln -sfn $CODE $B/code/LATEST                     # for runs without git (the feeder's Slurm job on a compute node)
else
  CODE=$(readlink -f $B/code/LATEST); [ -d "$CODE" ] || { echo "no git and no code/LATEST snapshot"; exit 2; }
fi
mark() { case $1 in s0) echo S0_OK;; mesh) echo MESH_OK;; abq) echo ABQ_OK;; post) echo POST_OK;; esac; }
prev() { case $1 in s0) echo "";; mesh) echo "";; abq) echo MESH_OK;; post) echo ABQ_OK;; esac; }
queued=$(squeue -u $USER -h -o "%j" | sort -u)
mkdir -p $B/lists; L=$(mktemp $B/lists/${ST}_$(date +%Y%m%d_%H%M%S)_XXXX.txt)
{ grep -v '^#' $T; [ -n "${DFAMON:-}" ] && sed -n 's/^#DFAMON //p' $T; } | grep -E "$ONLY" | while read TAG PART SRC SCALE SUMMARY REF; do
  [ -z "$TAG" ] && continue; D=$B/runs/$TAG
  [ -e $D/$(mark $ST) ] && continue
  # skip rows already queued for this stage (marker <STAGE>_QUEUED holds the job id; stale if that job left the queue)
  if [ -e $D/${ST}_QUEUED ] && squeue -h -j $(cat $D/${ST}_QUEUED) 2>/dev/null | grep -q .; then continue; fi
  P=$(prev $ST); [ -n "$P" ] && [ ! -e $D/$P ] && continue
  echo "$TAG $PART $SRC $SCALE $SUMMARY $REF" >> $L
done
N=$(wc -l < $L); [ $N = 0 ] && { echo NONE; rm -f -- "${L:?}"; exit 0; }
W="${WAIT:+--wait} --export=ALL,LW_CODE=$CODE"
submit() {
case $ST in
 s0)   sbatch --parsable $W --job-name=lw_s0 --array=0-$((N-1))%${MAXK:-10} $CODE/run_s0.sh $L;;
 mesh) sbatch --parsable $W --job-name=lw_mesh --time=${TIME:-03:00:00} --mem=${MEM:-48G} --array=0-$((N-1))%${MAXK:-8} $CODE/run_mesh.sh $L;;
 abq)  read R P _ < <($S/abq_tokens.sh)   # 4 fields since the study/total split; the first two are the totals
       case $CPUS in 4) t=76;; 6) t=94;; 8) t=111;; 12) t=135;; *) t=$(python3 -c "import math;print(math.ceil(50*$CPUS**0.422))");; esac
       K=$(( (CAP - R - P) / t )); [ $K -gt ${MAXK:-7} ] && K=${MAXK:-7}
       [ $K -lt 1 ] && { echo "token budget exhausted: held $R pending $P cap $CAP"; exit 3; }
       echo "tokens held $R pending $P -> %$K x $t" >&2
       sbatch --parsable $W --job-name=lw_abq --cpus-per-task=$CPUS --mem=${MEM:-40G} --time=${TIME:-02:00:00} \
         --array=0-$((N-1))%$K $CODE/run_abq.sh $L;;
 post) sbatch --parsable $W --job-name=lw_post --array=0-$((N-1))%${MAXK:-8} $CODE/run_post.sh $L;;
esac
}
JID=$(submit)
RC=$?; echo "$JID"; [ -n "$JID" ] && [ $RC = 0 ] && cut -d' ' -f1 $L | while read t; do mkdir -p $B/runs/$t; echo "$JID" > $B/runs/$t/${ST}_QUEUED; done
