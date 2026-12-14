# Getting the designs from Isambard to BluePebble (for BRIEF_bluepebble_abaqus.md §2)

**A direct copy is not possible** (checked 2026-12-14). From Isambard, `bp1-login.acrc.bris.ac.uk` does not resolve: it is inside the UoB network. In the other direction, Isambard logins need short-lived certificates issued through a browser, so BluePebble cannot pull unattended. Stage the files through the laptop. That is one copy down and one copy up of a ~0.3 GB bundle (0.32 GB without dshell).

## Bundle on Isambard

`/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/abaqus_bundle/` is built by `docs/lightweighting/scripts/abaqus_bundle.sh` (add the argument `dshell` to include the watertight dshell designs):

| Folder | Content | Brief §2 row |
|---|---|---|
| `solid/<Part>/original_tessellated.stl.gz`, `solid/Solid *.step` | The original solids: dshell's 0.02 mm tessellation of the STEP, and the STEP files themselves | Solid |
| `cshell_default/<Part>/` | `final_design.stl.gz` (watertight, multi-shell), `summary.json` (masses, c/c\*, λ₁/λ\*), `config_used.json` (supports, loads, hole radii) | cshell default |
| `uniform_shell/L-bracket/` | cshell `uniformwall2` (uniform outward d_u plus inner a_u) | Uniform shell |
| `cshell_dfamon/<Part>/` | DfAM-on designs | dfamon |
| `dshell_rw2_default/{L-bracket,MBB}/` | Per-region-wall dshell designs, **after the watertight re-export** (`watertight_export.md`); also `regions.csv` | dshell per-region |
| `MANIFEST.sha256` | SHA-256 of every file | S0 check |

The S0 volume check uses the masses in each `summary.json` (`mass.final_g`, `mass.solid_g`; density 1.04 g/cm³). cshell STLs are in mm.

## Laptop (PowerShell), two steps

```powershell
# 1. Isambard -> laptop (local disk, not OneDrive)
scp -r b6bl.aip2.isambard:/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/abaqus_bundle C:\Temp\abaqus_bundle
# 2. laptop -> BluePebble ($WORK, per the bluepebble skill)
scp -r C:\Temp\abaqus_bundle <bluepebble-alias>:/user/work/<user>/shell-lightweighting/abaqus/bundle
```

On BluePebble: `cd $WORK/shell-lightweighting/abaqus/bundle && sha256sum -c MANIFEST.sha256 && gunzip -k */*/*.gz`. Re-run both copies after the dshell designs are added: the manifest changes, and `scp -r` overwrites.
