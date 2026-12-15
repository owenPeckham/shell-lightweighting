"""
Buckling mode shapes of the solid and the final design, with the global / local / BC tag (PLAN_lightweighting §12 B1).

    python -m dshell modes <run_dir> [...] [--force]      ->  <run_dir>/modes.json, modes.npz, modes.log

For each design the static solve and the LOBPCG eigen-solve of dshell/buckling.py are repeated on the optimisation
grid (the same model as the run: K_sigma excluded within buckling.exclude_bc_mm of clamps and below fill vf_min), and
the first three positive modes (lambda_1 <= lambda_2 <= lambda_3) are kept.

Tag (shared definition with the cshell report; dshell/modetag.py): cross-section distortion.
  - **local** iff D > modetag.D_CRIT, else **global**; D = sum over regions R of e_R D_R, e_R = R's share of the modal
    strain energy U_e = 1/2 phi_e^T K_e phi_e, D_R = share of R's modal displacement (sum fill |phi|^2 over its cells)
    not explained by a rigid motion of each cross-section (struts: sections of one FE cell along the skeleton) or of
    the whole region (joints, mounts). A strut bow moves sections rigidly (D ~ 0); wall buckling distorts them.
  - also **BC** if more than 50 % lies in cells within buckling.exclude_bc_mm (2 mm) of a clamped node.
  - reported with each mode: D, the most energetic region (id, kind, energy share, D_R), and the former energy shares
    E_v (share within 3 * manufacturing.t_min_mm of an interior void surface), V_v (material-volume share there) and
    the former tag (tag_energy: local iff E_v > 0.5 and E_v >= 1.5 V_v), for comparison only.
Distances are from FE cell centres: to the nearest cavity sample of the SDF grid (Euclidean distance transform, sdf_mm
resolution, minimum over the FE cell's block) and to the nearest clamped FE node.

The run directory is rebuilt from config_used.json and run_info.json (geometry, SDF and segmentation are
deterministic; the final design is (k, s) of lightweight.selected with run_info's rank order). If the run kept the
solid, the second design is the best candidate that failed the check (labelled so); if there is none, only the solid
is analysed. lambda_1 of each design is compared with the value the run recorded on the same grid (relative
tolerance 1e-3; `consistent` in modes.json).
"""
from __future__ import annotations

import json
import os
import time

import numpy as np

N_SHOW = 3
TAG_SHARE = 0.5
TAG_RATIO = 1.5
LAM_RTOL = 1e-3


def classify(energy, near_void, near_clamp, volume=None, share: float = TAG_SHARE, ratio: float = TAG_RATIO) -> dict:
    """Tag one mode from its per-cell strain energy, per-cell material volume and two boolean cell masks.

    E_v = energy share near voids, V_v = material-volume share of the same cells (volume None: uniform).
    local iff E_v > share and E_v >= ratio * V_v (energy concentrated near voids beyond their volume share);
    BC iff the energy share near clamps > share."""
    e = np.asarray(energy, float)
    nv = np.asarray(near_void, bool)
    vol = np.ones_like(e) if volume is None else np.asarray(volume, float)
    tot = max(float(e.sum()), 1e-300)
    sv = float(e[nv].sum() / tot)
    vv = float(vol[nv].sum() / max(float(vol.sum()), 1e-300))
    sb = float(e[np.asarray(near_clamp, bool)].sum() / tot)
    tag = "local" if (sv > share and sv >= ratio * vv) else "global"
    bc = bool(sb > share)
    return dict(tag=tag, tag_energy=tag, bc=bc, label=tag + (" + BC" if bc else ""), void_share=sv, void_volume_share=vv,
                void_ratio=float(sv / vv) if vv > 0 else (float("inf") if sv > 0 else None), bc_share=sb)


def cavity_distance(grid, psi, mesh, fe_k) -> tuple[np.ndarray, float]:
    """Distance (mm) of each FE cell to the nearest enclosed-void sample (inf if the design has no cavity), and the
    cavity volume (mm3). psi: full SDF-grid design field (> 0 void)."""
    from scipy import ndimage
    _, voids, lab = grid.small_voids(psi, 0.0)
    if not voids:
        return np.full(mesh.n_cells, np.inf), 0.0
    cav = np.isin(lab, [v["label"] for v in voids])
    del lab
    d = ndimage.distance_transform_edt(~cav).astype(np.float32) * np.float32(grid.h)
    del cav
    k = int(fe_k)
    nx, ny, nz = np.array(d.shape) // k
    db = d[:nx * k, :ny * k, :nz * k].reshape(nx, k, ny, k, nz, k).min((1, 3, 5))
    del d
    ijk = mesh.cell_ijk
    return db[ijk[:, 0], ijk[:, 1], ijk[:, 2]].astype(np.float64), float(sum(v["volume_mm3"] for v in voids))


def surface_cells(mesh) -> np.ndarray:
    """Indices of FE cells with at least one face neighbour missing (the rasterised surface)."""
    occ = np.zeros(np.array(mesh.grid_shape) + 2, bool)
    ijk = mesh.cell_ijk + 1
    occ[ijk[:, 0], ijk[:, 1], ijk[:, 2]] = True
    surf = np.zeros(mesh.n_cells, bool)
    for ax in range(3):
        for s in (-1, 1):
            n = ijk.copy()
            n[:, ax] += s
            surf |= ~occ[n[:, 0], n[:, 1], n[:, 2]]
    return np.where(surf)[0]


def mode_set(r, design, label, fe_k=None, warm=None, n_show=N_SHOW):
    """FE + buckling of one design; returns (json dict, npz arrays, warm start)."""
    from . import buckling
    from scipy.spatial import cKDTree
    cfg = r.cfg
    b, mat = cfg["buckling"], cfg["material"]
    t0 = time.time()
    met = r.analyse(design, f"modes_{label}", fe_k=fe_k, buckle=True, warm=warm, keep_modes=True)
    mesh, bk, w = met.pop("_mesh"), met["buckling"], met.pop("_warm")
    phi_all = w.phi                                                        # (n_nodes, 3, block), mu descending
    mu = np.asarray(bk["mu"])
    pos = [j for j in range(len(mu)) if mu[j] > 0][:n_show]
    kf = r.grid.k if fe_k is None else int(fe_k)
    psi = r.psi_full(design)
    dvoid, vcav = cavity_distance(r.grid, psi, mesh, kf)
    del psi
    r_loc = 3.0 * float(cfg["manufacturing"]["t_min_mm"])
    near_void = dvoid <= r_loc
    near_clamp = np.zeros(mesh.n_cells, bool)
    fx = met.pop("_fixed_xyz")
    if len(fx):
        d, _ = cKDTree(np.asarray(fx, float)).query(mesh.cell_centres, distance_upper_bound=b["exclude_bc_mm"] + 1e-9)
        near_clamp = np.isfinite(d)
    from . import modetag
    cell_region = r.grid.fe_cell_labels(r.seg.label_ext_c, mesh.cell_ijk, kf)
    kinds = {int(g["id"]): g["kind"] for g in r.seg.regions}
    groups = modetag.cell_groups(mesh.cell_centres, cell_region, kinds, r.seg.skel_pts, r.seg.skel_region, mesh.h)
    surf = surface_cells(mesh)
    arrays = {"pts": mesh.cell_centres[surf].astype(np.float32)}
    res = bk.get("residuals") or [bk.get("residual")]
    modes = []
    for i, j in enumerate(pos):
        phi = phi_all[:, :, j]
        e = buckling.mode_energy(mesh, phi, mat["E_MPa"], mat["nu"])
        m = classify(e, near_void, near_clamp, mesh.vf)
        dist = modetag.distortion(phi[mesh.conn].mean(1), e, mesh.vf, cell_region, groups, mesh.cell_centres, kinds)
        m.update(tag=dist["tag"], label=dist["tag"] + (" + BC" if m["bc"] else ""), D=dist["D"],
                 top_region=dist["top_region"], top_kind=dist["top_kind"], top_energy_share=dist["top_energy_share"],
                 top_D=dist["top_D"], region_D=dist["regions"])
        m.update(j=i + 1, lam=float(1.0 / mu[j]), residual=float(res[j]) if j < len(res) and res[j] is not None else None)
        modes.append(m)
        amp = float(np.abs(phi).max()) or 1.0
        arrays[f"phi{i + 1}"] = (phi[mesh.conn[surf]].mean(1) / amp).astype(np.float32)
    out = dict(label=label, k=design.get("k"), s=design.get("s"), fe_mm=float(met["fe_mm"]), ndof=int(met["ndof"]),
               compliance=float(met["compliance"]), lam1=float(bk["lam1"]), V_ratio=float(met["volume_field"] / r.V0_field),
               converged=bool(bk["converged"]), eig_iterations=int(bk["iterations"]), cavity_mm3=vcav,
               cells_near_void=int(near_void.sum()), cells_near_clamp=int(near_clamp.sum()), n_cells=int(mesh.n_cells),
               modes=modes, time_s=time.time() - t0)
    return out, arrays, w


def compute(r, final=None, refs=None, n_show=N_SHOW):
    """Mode sets of the solid and (optionally) the final design for a set-up Run with r.order.

    final: dict(k, s, role) or None; role: 'final' (accepted) or 'best candidate (rejected; solid kept)'.
    refs: recorded lambda_1 on the optimisation grid, dict(solid=..., final=...) (None entries skipped).
    Writes modes.json and modes.npz into r.out; returns the json dict. r.history and r.timings are left as found."""
    from .lightweight import Lightweight
    t0 = time.time()
    n_hist, t_fe, stage = len(r.history), r.timings.get("fe"), r.stage
    r.stage = "modes"
    lw = Lightweight(r)
    base = dict(solid=sorted(r.mount_ids | set(r.candidates)), hollow=[], s=0.0, original=True, feasible=True, voids=[],
                filled_mm3=0.0)
    designs = [("solid", "solid", base)]
    if final is not None and final.get("k") is not None:
        designs.append(("final", final.get("role", "final"), lw.design(int(final["k"]), float(final["s"]),
                                                                       walls=final.get("walls"))))
    cfg = r.cfg
    from . import modetag
    J = dict(definition=dict(local=f"D > {modetag.D_CRIT:g}: " + modetag.DEFINITION, D_crit=modetag.D_CRIT,
                             schema=modetag.SCHEMA,
                             energy_tag=f"former tag (tag_energy): E_v > {TAG_SHARE:g} and E_v >= {TAG_RATIO:g} V_v, "
                                        "E_v = share of modal strain energy in cells within 3 t_min of an interior void "
                                        "surface, V_v = share of material volume in the same cells",
                             ratio=TAG_RATIO,
                             BC=f"> {100 * TAG_SHARE:.0f} % within exclude_bc_mm of a clamped node",
                             local_radius_mm=3.0 * float(cfg["manufacturing"]["t_min_mm"]),
                             exclude_bc_mm=float(cfg["buckling"]["exclude_bc_mm"]), share=TAG_SHARE,
                             energy="U_e = 1/2 phi_e^T K_e phi_e"),
             grid="optimisation", designs={}, lam_rtol=LAM_RTOL)
    A = {}
    warm = None
    ok = True
    for key, role, d in designs:
        r.log(f"  modes: {key} ({role})")
        js, arr, warm = mode_set(r, d, key, warm=warm, n_show=n_show)
        js["role"] = role
        ref = (refs or {}).get(key)
        if ref is not None and np.isfinite(ref):
            js["lam1_recorded"] = float(ref)
            js["lam1_rel_diff"] = float(abs(js["lam1"] - ref) / abs(ref))
            js["consistent"] = bool(js["lam1_rel_diff"] <= LAM_RTOL)
            ok &= js["consistent"]
        r.log(f"  modes {key}: lambda = {[round(m['lam'], 5) for m in js['modes']]}, tags "
              f"{[m['label'] for m in js['modes']]}, D {[round(m['D'], 3) for m in js['modes']]}" + (f"; lambda1 recorded {ref:.6g}, rel diff "
                                                         f"{js['lam1_rel_diff']:.1e}" if 'lam1_rel_diff' in js else ""))
        J["designs"][key] = js
        A.update({f"{key}_{k}": v for k, v in arr.items()})
    J["consistent"] = bool(ok)
    J["time_s"] = time.time() - t0
    from . import util
    util.write_json(os.path.join(r.out, "modes.json"), J)
    np.savez_compressed(os.path.join(r.out, "modes.npz"), **A)
    del r.history[n_hist:]
    if t_fe is None:
        r.timings.pop("fe", None)
    else:
        r.timings["fe"] = t_fe
    r.timings["modes"] = J["time_s"]
    r.stage = stage
    return J


def final_spec(lw_info: dict):
    """(final dict for compute, refs) from run_info['lightweight'] (or Lightweight.info())."""
    sel = lw_info.get("selected") or None
    refs = dict(solid=(lw_info.get("reference") or {}).get("lam1_0"))
    if not sel:
        return None, refs
    role = "final" if lw_info.get("accepted") else "best candidate (rejected; solid kept)"
    refs["final"] = sel.get("lam1")
    return dict(k=sel["k"], s=sel["s"], walls=sel.get("walls"), role=role), refs


def modes_for_run_dir(run_dir: str, force: bool = False) -> dict | None:
    """Recompute the mode sets of a finished lightweight run directory (idempotent unless force)."""
    from . import optimise
    run_dir = os.path.abspath(run_dir)
    jp = os.path.join(run_dir, "modes.json")
    if not force and os.path.isfile(jp) and os.path.isfile(os.path.join(run_dir, "modes.npz")):
        print(f"[modes] {run_dir}: modes.json exists (use --force to recompute)")
        with open(jp, encoding="utf-8") as f:
            return json.load(f)
    with open(os.path.join(run_dir, "run_info.json"), encoding="utf-8") as f:
        info = json.load(f)
    lwi = info.get("lightweight")
    if lwi is None:
        print(f"[modes] {run_dir}: not a lightweight run (no buckling analysis): skipped")
        return None
    with open(os.path.join(run_dir, "config_used.json"), encoding="utf-8") as f:
        cfg = json.load(f)
    from . import config as config_mod
    cfg = config_mod.load(cfg, dict(output_dir=os.path.dirname(run_dir), name=os.path.basename(run_dir)))
    r = optimise.Run(cfg)
    logp = os.path.join(run_dir, "modes.log")
    open(logp, "w").close()

    def log(msg):
        print(msg, flush=True)
        with open(logp, "a", encoding="utf-8") as f:
            f.write(msg + "\n")
    r.log = log
    r.setup()
    r.order = [int(i) for i in info["rank_order"]]
    final, refs = final_spec(lwi)
    J = compute(r, final, refs)
    if final is not None:
        sel = lwi["selected"]
        v_rec, v_new = sel.get("V_ratio"), J["designs"]["final"]["V_ratio"]
        J["designs"]["final"]["V_ratio_recorded"] = v_rec
        from . import util
        util.write_json(jp, J)
        log(f"  final design V/V0 rebuilt {v_new:.6f} vs recorded {v_rec}")
    log(f"[modes] {run_dir}: lambda1 consistent with the run: {J['consistent']} ({J['time_s']:.0f} s)")
    return J
