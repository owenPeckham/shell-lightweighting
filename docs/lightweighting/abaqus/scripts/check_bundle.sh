#!/bin/bash
# check_bundle.sh [sleep_s] -- one check (after sleeping) for the dshell re-upload: prints the TRANSFER_DONE state.
sleep ${1:-1200}; F=/user/work/ub19899/shell-lightweighting/abaqus/bundle/TRANSFER_DONE
if [ -e $F ]; then echo "BUNDLE $(date -Is) $(tr '\n' ' ' < $F)"; else echo "BUNDLE $(date -Is) TRANSFER_DONE missing (copy in progress)"; fi
grep -q "transfer=2" $F 2>/dev/null && ! grep -q "dshell_rw2_default entries: 0" $F && echo "DSHELL_ARRIVED"
exit 0
