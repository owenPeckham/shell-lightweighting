#!/bin/bash
#SBATCH --job-name=lwr_plate
#SBATCH --cpus-per-task=72
#SBATCH --mem=32G
#SBATCH --time=00:40:00
#SBATCH --output=logs/%x_%j.out
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
python docs/lightweighting/dshell_jobs/plate_probe2.py
