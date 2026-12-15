#!/bin/bash
# Rebuild the lightweighting report in one CPU job: collect runs_summary.csv, pre-render (decimate) geometry, build HTML.
#   cd ~/shell-lightweighting && sbatch docs/lightweighting/scripts/report_job.sh            (Isambard-AI wrapper)
# Elsewhere: run the three python lines below directly (LWR_DATA = the directory holding runs_cshell/ and runs_dshell/).
#SBATCH --job-name=lwr_report
#SBATCH --cpus-per-task=72
#SBATCH --mem=32G
#SBATCH --time=00:45:00
#SBATCH --output=logs/%x_%j.out
set -eo pipefail
source cshell/cluster/env.sh
export TMPDIR=$SCRATCH/tmp/${SLURM_JOB_ID:-login}; mkdir -p "$TMPDIR"; trap 'rm -rf "$TMPDIR"' EXIT
S=docs/lightweighting/scripts
python $S/build_report.py --collect-only
python $S/prerender.py --workers 24
python $S/build_report.py
