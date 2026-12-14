#!/bin/bash
# Bundle the designs for the BluePebble Abaqus re-analysis (docs/lightweighting/abaqus/BRIEF_bluepebble_abaqus.md §2).
# Isambard cannot reach BluePebble (and vice versa), so the bundle is staged via the laptop (TRANSFER.md).
#   sbatch docs/lightweighting/scripts/abaqus_bundle.sh [dshell]   # "dshell": add the watertight dshell designs
#SBATCH --job-name=abq_bundle
#SBATCH --cpus-per-task=72
#SBATCH --mem=8G
#SBATCH --time=00:30:00
#SBATCH --output=logs/%x_%j.out
set -euo pipefail
R=/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting
B=$R/abaqus_bundle; mkdir -p "$B"
add() {  # <tool> <run> <Part> <name in bundle>
  local src=$R/runs_$1/LWR/$2/$3 dst=$B/$4/$3; mkdir -p "$dst"
  for f in summary.json config_used.json run_info.json regions.csv; do [ -f "$src/$f" ] && cp -p "$src/$f" "$dst/"; done
  pigz -p 16 -c "$src/final_design.stl" > "$dst/final_design.stl.gz"
}
for p in Cantilever L-bracket MBB; do add cshell default $p cshell_default; add cshell dfamon $p cshell_dfamon
  mkdir -p $B/solid/$p; pigz -p 16 -c $R/runs_dshell/LWR/rw2_default/$p/original.stl > $B/solid/$p/original_tessellated.stl.gz; done
add cshell uniformwall2 L-bracket uniform_shell
if [ "${1:-}" = dshell ]; then for p in L-bracket MBB; do add dshell rw2_default $p dshell_rw2_default; done; fi
cp -p $HOME/shell-lightweighting/examples/parts/*.step $B/solid/ 2>/dev/null || true
cd "$B" && find . -type f ! -name MANIFEST.sha256 -print0 | sort -z | xargs -0 sha256sum > MANIFEST.sha256
du -sh "$B"; wc -l MANIFEST.sha256
