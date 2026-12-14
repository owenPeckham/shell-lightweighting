#!/bin/bash
#SBATCH --job-name=lwr_detprobe
#SBATCH --cpus-per-task=72
#SBATCH --mem=16G
#SBATCH --time=00:15:00
#SBATCH --output=logs/%x_%j.out
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
echo "--- default threads"; python docs/lightweighting/dshell_jobs/det_probe.py
echo "--- 1 thread"; OMP_NUM_THREADS=1 OPENBLAS_NUM_THREADS=1 python docs/lightweighting/dshell_jobs/det_probe.py
