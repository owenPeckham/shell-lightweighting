#!/bin/bash
# watch_array.sh <jobid> [n_already_seen] -- exit when the number of finished tasks exceeds n (or the array is gone);
# prints the task states.  For a background watcher: re-run with the printed count to wait for the next completion.
J=$1; N0=${2:-0}
while true; do
  F=$(sacct -j $J -X -n -o State | grep -cvE "PENDING|RUNNING|REQUEUED")
  Q=$(squeue -h -j $J 2>/dev/null | wc -l)
  if [ $F -gt $N0 ] || [ $Q = 0 ]; then echo "FINISHED $F (queued/running lines $Q) $(date -Is)"; sacct -j $J -X -n -o JobID%14,State,Elapsed,MaxRSS,NodeList; exit 0; fi
  sleep 120
done
