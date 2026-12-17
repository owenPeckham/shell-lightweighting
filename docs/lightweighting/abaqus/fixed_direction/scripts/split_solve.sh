#!/bin/bash
#SBATCH --account=eeme036104
#SBATCH --partition=test
#SBATCH --nodes=1
#SBATCH --cpus-per-task=12
#SBATCH --mem=160G
#SBATCH --time=00:59:00
#SBATCH --job-name=lw_abq
#SBATCH --output=/user/work/ub19899/shell-lightweighting/abaqus_fd/split_%j.out
# split_solve.sh <run root> <tag> <Buckle|Static>: one step of a two-step linear deck on its own, in-core, so that it fits the 1 h `test` nodes.
# Both steps start from the unloaded base state, so splitting changes nothing. When both halves are done: merged into the run directory, ABQ_OK.
R=$1; T=$2; K=$3; O=Static; [ $K = Static ] && O=Buckle; S=/user/work/ub19899/shell-lightweighting/abaqus_fd/pkg/scripts; V=$S/vendor_ch4/a5/vendor; PY=/user/work/ub19899/Chapter_4/requirements/a5/env/bin/python
D=$R/$T/split_$K; J=${T}_$K; mkdir -p $D; cd $D || exit 1; rm -f OK $J.lck; module purge >/dev/null 2>&1; module load apps/abaqus/2023-1
export TMPDIR=/user/work/ub19899/tmp/$SLURM_JOB_ID; mkdir -p $TMPDIR; trap 'rm -rf $TMPDIR' EXIT; echo "$J $(hostname) $(date)"
python3 $S/redeck.py $R/$T $T; $PY $S/fixed_load.py $R/$T/$T.inp || exit 3
$PY - $R/$T/$T.inp $J.inp $K <<'P' || exit 3
import sys
t=open(sys.argv[1]).read(); s='** '+'-'*64+'\n'; b,c=t.index(s+'*Step, name=Buckle'),t.index(s+'*Step, name=Static'); assert b<c and '*Dsload' not in t
open(sys.argv[2],'w').write(t[:c] if sys.argv[3]=='Buckle' else t[:b]+t[c:])
P
abaqus job=$J input=$J.inp cpus=$SLURM_CPUS_PER_TASK mp_mode=threads scratch=$TMPDIR memory="$((SLURM_MEM_PER_NODE*88/100))mb" interactive ask_delete=OFF > solve.log 2>&1
echo "solved $(date)"; if grep -q "COMPLETED SUCCESSFULLY" $J.sta; then
abaqus python $V/extract_v2.py $J > extract.log 2>&1; [ $K = Static ] && abaqus python $V/export_field.py $J.odb ${J}_field.npz Static > field.log 2>&1
[ -s ${J}_res.npz ] && touch OK; rm -f $J.stt $J.mdl $J.prt; echo "extracted $(date)"
[ -e ../split_$O/OK ] && $PY - $R/$T $T <<'P' && touch $R/$T/ABQ_OK && echo "MERGED $(date)"
import numpy as np,os,shutil,sys
d,t=sys.argv[1:]; b,s=[dict(np.load(f'{d}/split_{k}/{t}_{k}_res.npz',allow_pickle=True)) for k in('Buckle','Static')]; assert np.array_equal(b['X'],s['X']) and 'bk_eig' in b and 'st_ALLWK' in s
np.savez(f'{d}/{t}_res.npz',**{**s,**{k:v for k,v in b.items() if k.startswith('bk_') or k not in s}})
shutil.copy(f'{d}/split_Static/{t}_Static_field.npz',f'{d}/{t}_field.npz')
for e in('msg','dat','sta'): shutil.copy(f'{d}/split_Buckle/{t}_Buckle.{e}',f'{d}/{t}.{e}')
if os.path.exists(f'{d}/split_Buckle/{t}_Buckle.fil'): shutil.move(f'{d}/split_Buckle/{t}_Buckle.fil',f'{d}/{t}.fil')
P
fi
exit 0
