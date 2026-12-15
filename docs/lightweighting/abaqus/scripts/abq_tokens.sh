#!/bin/bash
# abq_tokens.sh -- Abaqus licence tokens held (RUNNING) and potentially held (PENDING) by all of $USER's jobs.
# A job counts as Abaqus if its batch script loads the Abaqus module or runs `abaqus job|python|cae` (cached per job id). Tokens from the UoB table.
tok() { case $1 in 1) echo 50;; 2) echo 59;; 4) echo 76;; 6) echo 94;; 8) echo 111;; 12) echo 135;;
        *) python3 -c "import math;print(math.ceil(50*$1**0.422))";; esac; }
C=/user/work/ub19899/shell-lightweighting/abaqus/.abqcache; mkdir -p $C; R=0; P=0; RL=0; PL=0
while read id st cpus name; do
  base=${id%%_*}; f=$C/$base
  if [ ! -e $f ]; then scontrol write batch_script $base - 2>/dev/null | grep -qiE "module load apps/abaqus|^[^#]*\babaqus (job|python|cae|interactive)" && echo 1 > $f || echo 0 > $f; fi
  [ "$(cat $f)" = 1 ] || continue
  t=$(tok $cpus); [ "$st" = RUNNING ] && R=$((R+t)) || P=$((P+t))
  case $name in lw_*) [ "$st" = RUNNING ] && RL=$((RL+t)) || PL=$((PL+t));; esac
done < <(squeue -u $USER -h -r -o "%i %T %C %j")
# all Abaqus jobs (held, pending), then this study's own lw_* jobs (held, pending)
echo "$R $P $RL $PL"
