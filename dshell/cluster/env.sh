# Source in every dshell job (Isambard-AI): the shared cshell conda env (dshell's deps are installed there),
# TMPDIR on scratch, cd to the checkout the job was submitted from. Other machines: `pip install -r dshell/requirements.txt`.
source cshell/cluster/env.sh
export DSHELL_THREADS=${SLURM_CPUS_PER_TASK:-$(nproc)}
