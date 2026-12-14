# Transfer log: Isambard → laptop → BluePebble (Abaqus re-analysis bundle)

Method: `TRANSFER.md` (staged through the laptop's local disk `C:\Temp\abaqus_bundle`, not OneDrive).
Destination on BluePebble: `/user/work/ub19899/shell-lightweighting/abaqus/bundle` (login `ub19899@bp1-login.acrc.bris.ac.uk`).
Source on Isambard: `b6bl.aip2.isambard:/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting/abaqus_bundle`.

## Transfer 1 (2026-12-14, 22:00–22:20 GMT): without dshell

| Where | Files | Size (bytes) | Check |
|---|---|---|---|
| Isambard | 35 (34 manifest entries + `MANIFEST.sha256`) | 377,181,765 (`du -sb`) | — |
| Laptop | 35 | 377,120,325 | 34/34 hashes match the manifest |
| BluePebble | 35 → 45 after `gunzip -kf` (10 `.gz`) | 1,361,254,205 after unpacking | `sha256sum -c MANIFEST.sha256`: all OK |

Contents: `solid/` (3 tessellated STLs + 3 STEP), `cshell_default/` ×3, `cshell_dfamon/` ×3, `uniform_shell/L-bracket`;
each design folder has `final_design.stl(.gz)`, `summary.json`, `config_used.json`, `run_info.json`.
Marker `bundle/TRANSFER_DONE` written after verification (transfer=1, manifest sha256 `f12cedbe…22ad8`, 0 dshell entries).

## Watch for the dshell designs

Isambard `MANIFEST.sha256` checked every 20 min (one background wait per check): 22:40 none; 23:00 10
`dshell_rw2_default` entries (manifest written 22:40:18). `sha256sum -c` on Isambard passed before copying.

## Transfer 2 (2026-12-14, 23:00–23:06 GMT): full bundle with dshell

`TRANSFER_DONE` removed on BluePebble first (copy in progress), the transfer-1 laptop copy kept as `C:\Temp\abaqus_bundle_t1`.

| Where | Files | Size (bytes) | Check |
|---|---|---|---|
| Isambard | 45 (44 manifest entries + manifest) | 412,003,115 (`du -sb`) | `sha256sum -c`: OK |
| Laptop | 45 | 411,929,387 | `sha256sum -c`: OK |
| BluePebble | 45 → 57 after `gunzip -kf` (12 `.gz`) | 1,483,490,923 after unpacking | `sha256sum -c MANIFEST.sha256`: all OK |

New: `dshell_rw2_default/{L-bracket,MBB}/` with `final_design.stl(.gz)`, `regions.csv`, `summary.json`,
`config_used.json`, `run_info.json`. Marker rewritten: transfer=2, verified 2026-12-14T23:05:35Z, manifest sha256
`dbba02b3a783c99a89d52106f937a5f79ae731c09280a1f3c311a0da0569bf0e`, 44 entries, 10 dshell entries.

**The dshell designs are included.** Transfer-1 files not in the new manifest: none (the new manifest is a superset).

## Notes

- Key login to BluePebble from the laptop works with Windows OpenSSH (`C:\Windows\System32\OpenSSH\ssh.exe`, which
  uses the Windows ssh-agent); Git Bash's own `ssh` is refused (publickey), so use the Windows client in scripts.
- The Isambard certificate (`clifton`) was valid 2026-12-14 21:29 to 2026-12-15 09:29.
