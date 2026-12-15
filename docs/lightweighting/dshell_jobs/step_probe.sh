#!/bin/bash
# STEP export of a finished run's final_design.stl (timing + validity). Usage: sbatch step_probe.sh <run_dir>
#SBATCH --job-name=lwr_step_probe
#SBATCH --cpus-per-task=72
#SBATCH --mem=16G
#SBATCH --time=00:30:00
#SBATCH --output=logs/%x_%j.out
source dshell/cluster/env.sh; trap 'rm -rf "$TMPDIR"' EXIT
python - "$1" <<'PY'
import sys, time
sys.path.insert(0, ".")
from dshell import geometry
d = sys.argv[1]; t0 = time.time()
info = geometry.mesh_to_step(d + "/final_design.stl", d + "/final_design.step", 200000)
print(info, f"{time.time() - t0:.0f} s")
s = geometry.load_step(d + "/final_design.step")
print("reloaded: volume", geometry.volume(s), "faces", len(geometry.faces(s)), "valid", geometry.is_valid(s))
PY
