#!/bin/bash
# watch_origin.sh <repo> [interval_s] -- fetch every interval; exit (printing the changed refs) when any origin ref moves.
R=${1:-.}; I=${2:-1200}
snap() { git -C "$R" for-each-ref --format='%(refname:short) %(objectname:short)' refs/remotes/origin | grep -v abaqus-reanalysis | sort; }
git -C "$R" fetch -q origin 2>/dev/null; A=$(snap)
while true; do sleep $I; git -C "$R" fetch -q --prune origin 2>/dev/null || continue; B=$(snap)
  if [ "$A" != "$B" ]; then echo "ORIGIN CHANGED $(date -Is)"; diff <(echo "$A") <(echo "$B"); exit 0; fi; done
