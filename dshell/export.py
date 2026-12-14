"""
Watertight multi-shell export of a design field (final_design.stl / best_candidate.stl) and the re-export command.

    python -m dshell export <run_dir> [...]     ->  final_design.stl, final_design.step, run_info/summary `final mesh`
                                                    block (the pre-export STL, STEP, run_info and summary are kept
                                                    once as *_raw.*)

Method (`watertight_mesh`):
  1. pad psi (> 0 void) by one cell of void, so no surface is cut open by the grid boundary;
  2. nudge |psi| < eps (eps = 1e-3 h, sign kept, 0 counts as void) so no iso-vertex lies on or within float32
     resolution of a grid node (coincident vertices are what merged into non-manifold edges before);
  3. Lewiner marching cubes of -psi at 0 (allow_degenerate=False), vertices kept as returned (no tolerance merge);
  4. drop degenerate (repeated-index) and duplicate faces; split into connected shells; signed volume per shell;
  5. drop every shell with |V| < min_volume (sub-floor voids are filled, small free material islands removed),
     together with any shell nested inside a dropped one (winding number of the dropped shell);
  6. orient: the largest shell (outer body) gets V > 0, so voids are V < 0 (one global flip; MC is consistent);
  7. checks: every undirected edge used exactly twice (watertight, manifold), every directed edge once (winding
     consistent), outer V > 0, voids V < 0, volume vs the design volume of the field (sum of clip(1/2 - psi/h)) h^3.
If a topology check fails, fallback: the step-3 mesh is re-sampled on a grid of h/2 as a signed distance (sign from
the libigl fast winding number, magnitude from the point-mesh distance near the surface) -> steps 1-7 again.

Plain alpha wrapping of the whole part (CGAL alpha_wrap_3) was considered and not used: it wraps from outside and
would fill the sealed internal voids, turning a hollow design solid.
"""
from __future__ import annotations

import json
import os
import shutil
import time

import numpy as np

NUDGE = 1e-3          # |psi| < NUDGE * h is moved to +-NUDGE * h (float32 STL resolution at 300 mm is ~3e-5 mm)


# --- mesh helpers -------------------------------------------------------------------------------
def _edges(F):
    return np.concatenate([F[:, [0, 1]], F[:, [1, 2]], F[:, [2, 0]]])


def _components(F, n_vertices):
    """Connected component of each face (vertex-shared; on a manifold MC surface = edge-shared)."""
    from scipy.sparse import coo_matrix
    from scipy.sparse.csgraph import connected_components
    e = _edges(F)
    A = coo_matrix((np.ones(len(e), np.int8), (e[:, 0], e[:, 1])), shape=(n_vertices, n_vertices))
    _, lab = connected_components(A, directed=False)
    return lab[F[:, 0]]


def _signed_volumes(V, F, flab, n):
    a, b, c = V[F[:, 0]], V[F[:, 1]], V[F[:, 2]]
    v6 = np.einsum("ij,ij->i", a, np.cross(b, c))
    return np.bincount(flab, v6, minlength=n) / 6.0


def _compact(V, F):
    used = np.unique(F)
    remap = np.full(len(V), -1, np.int64)
    remap[used] = np.arange(len(used))
    return V[used], remap[F]


def mesh_checks(V, F, ref_volume=None) -> dict:
    """Topology and volume checks of an indexed triangle mesh (no repair)."""
    V, F = np.asarray(V, np.float64), np.asarray(F, np.int64)
    e = _edges(F)
    und = np.sort(e, 1)
    _, cnt = np.unique(und, axis=0, return_counts=True)
    _, dcnt = np.unique(e, axis=0, return_counts=True)
    degen = int(((F[:, 0] == F[:, 1]) | (F[:, 1] == F[:, 2]) | (F[:, 0] == F[:, 2])).sum())
    area = 0.5 * np.linalg.norm(np.cross(V[F[:, 1]] - V[F[:, 0]], V[F[:, 2]] - V[F[:, 0]]), axis=1)
    n = 0
    vols = np.zeros(0)
    if len(F):
        flab = _components(F, len(V))
        n = int(flab.max()) + 1
        vols = _signed_volumes(V, F, flab, n)
    out = dict(faces=int(len(F)), vertices=int(len(V)), area_mm2=float(area.sum()), edges_not_2=int((cnt != 2).sum()),
               nonmanifold_edges=int((cnt > 2).sum()), boundary_edges=int((cnt == 1).sum()),
               watertight=bool(len(F) and (cnt == 2).all()), winding_consistent=bool(len(F) and (dcnt == 1).all()),
               degenerate_faces=degen, zero_area_faces=int((area <= 0).sum()), min_face_area_mm2=float(area.min()) if len(F) else None,
               shells=n, bodies=int((vols > 0).sum()), voids=int((vols < 0).sum()),
               outer_volume_mm3=float(vols.max()) if n else 0.0,
               void_volumes_mm3=sorted(float(-v) for v in vols if v < 0)[::-1][:50],
               volume_mm3=float(vols.sum()))
    if ref_volume:
        out["ref_volume_mm3"] = float(ref_volume)
        out["volume_rel_error"] = float(out["volume_mm3"] / ref_volume - 1.0)
    return out


def topology_ok(c: dict) -> bool:
    return bool(c["watertight"] and c["winding_consistent"] and c["edges_not_2"] == 0 and c["degenerate_faces"] == 0
                and c["zero_area_faces"] == 0 and c["shells"] >= 1 and c["outer_volume_mm3"] > 0)


def checks_pass(c: dict, vol_tol: float = 5e-3) -> bool:
    ok = c["watertight"] and c["winding_consistent"] and c["edges_not_2"] == 0 and c["degenerate_faces"] == 0 \
        and c["zero_area_faces"] == 0 and c["shells"] >= 1 and c["outer_volume_mm3"] > 0
    if "volume_rel_error" in c:
        ok = ok and abs(c["volume_rel_error"]) < vol_tol
    return bool(ok)


# --- extraction ---------------------------------------------------------------------------------
def _marching_cubes(psi, h, lo):
    """Padded, nudged Lewiner MC of the material (psi < 0); returns float64 (V, F) in model coordinates."""
    from skimage.measure import marching_cubes
    eps = NUDGE * h
    a = np.pad(np.asarray(psi, np.float64), 1, constant_values=max(float(np.max(psi)), h))
    small = np.abs(a) < eps
    a[small] = np.where(a[small] < 0, -eps, eps)                          # 0 counts as void
    v, f, _, _ = marching_cubes(-a, 0.0, spacing=(h,) * 3, allow_degenerate=False, method="lewiner")
    return v.astype(np.float64) + (np.asarray(lo, np.float64) - h), f.astype(np.int64)


def _clean(V, F, min_volume):
    """Steps 4-6: degenerate/duplicate faces, shells, drop small shells (and what they contain), orient."""
    import igl
    rep = (F[:, 0] == F[:, 1]) | (F[:, 1] == F[:, 2]) | (F[:, 0] == F[:, 2])
    F = F[~rep]
    _, first, cnt = np.unique(np.sort(F, 1), axis=0, return_index=True, return_counts=True)
    dup = int((cnt > 1).sum())
    if dup:                                                               # coincident faces: keep neither pair member
        keep = np.zeros(len(F), bool)
        keep[first[cnt == 1]] = True
        F = F[keep]
    V, F = _compact(V, F)
    flab = _components(F, len(V))
    n = int(flab.max()) + 1
    vol = _signed_volumes(V, F, flab, n)
    if vol[np.argmax(np.abs(vol))] < 0:                                   # outer body positive
        F, vol = F[:, ::-1].copy(), -vol
    main = int(np.argmax(vol))
    drop = set(int(i) for i in np.where(np.abs(vol) < min_volume)[0] if i != main)
    # nested inside a dropped shell -> dropped with it (bbox prefilter, then winding number of the dropped shell)
    order = np.argsort(flab, kind="stable")
    starts = np.searchsorted(flab[order], np.arange(n + 1))
    faces_of = [order[starts[i]:starts[i + 1]] for i in range(n)]
    vrep = np.array([F[faces_of[i][0], 0] for i in range(n)])
    bb = np.array([[V[F[faces_of[i]]].reshape(-1, 3).min(0), V[F[faces_of[i]]].reshape(-1, 3).max(0)] for i in range(n)])
    nested = 0
    for d in sorted(drop, key=lambda i: -abs(vol[i])):
        inside = np.where(np.all(bb[:, 0] >= bb[d, 0], 1) & np.all(bb[:, 1] <= bb[d, 1], 1))[0]
        inside = [int(i) for i in inside if i != d and i not in drop]
        if not inside:
            continue
        Vd, Fd = _compact(V, F[faces_of[d]])
        w = igl.winding_number(Vd, Fd.astype(np.int64), V[vrep[inside]])
        for i, wi in zip(inside, np.atleast_1d(w)):
            if abs(wi) > 0.5:
                drop.add(i)
                nested += 1
    keep = ~np.isin(flab, list(drop))
    pos = vol[list(drop)] if drop else np.zeros(0)
    info = dict(raw_shells=n, dropped_islands=int((pos > 0).sum()), dropped_islands_mm3=float(pos[pos > 0].sum()),
                filled_voids=int((pos < 0).sum()), filled_voids_mm3=float(-pos[pos < 0].sum()),
                dropped_nested=int(nested), duplicate_faces=dup, degenerate_removed=int(rep.sum()))
    V, F = _compact(V, F[keep])
    return V, F, info


def _fwn_field(V, F, h, lo, shape):
    """Signed distance-like psi of a (possibly open or non-manifold) mesh on a grid of spacing h, +1 cell margin:
    sign from the fast winding number (|w| > 1/2 inside; robust to holes and orientation), magnitude from the exact
    point-mesh distance on the nodes next to a sign change (else +-h). Returns (psi, origin)."""
    import igl
    from scipy import ndimage
    lo = np.asarray(lo, np.float64) - h
    shape = tuple(int(s) + 2 for s in shape)
    ax = [lo[i] + h * np.arange(shape[i]) for i in range(3)]
    Vc, Fc = np.ascontiguousarray(V, np.float64), np.ascontiguousarray(F, np.int64)
    inside = np.zeros(shape, bool)
    nb = max(1, int(2e7 // (shape[1] * shape[2])))                        # slabs per call: bounded memory
    for i in range(0, shape[0], nb):
        Q = np.stack(np.meshgrid(ax[0][i:i + nb], ax[1], ax[2], indexing="ij"), -1).reshape(-1, 3)
        inside[i:i + nb] = (np.abs(igl.fast_winding_number(Vc, Fc, Q)) > 0.5).reshape((-1,) + shape[1:])
    band = ndimage.binary_dilation(inside) & ~ndimage.binary_erosion(inside, border_value=0)
    idx = np.argwhere(band)
    Q = lo + h * idx
    d2, _, _ = igl.point_mesh_squared_distance(Q, Vc, Fc)
    out = np.where(inside, -h, h)
    out[tuple(idx.T)] = np.where(inside[tuple(idx.T)], -1.0, 1.0) * np.minimum(np.sqrt(d2), h)
    return out, lo


def watertight_mesh(psi, h, lo, min_volume=0.5, ref_volume=None, fallback=True):
    """Watertight, manifold, consistently oriented multi-shell surface of {psi < 0}. Returns (V, F, info).
    fallback: True (on a topology failure), False, or "force" (always; for tests)."""
    t0 = time.time()
    if ref_volume is None:
        ref_volume = float(np.clip(0.5 - np.asarray(psi, np.float64) / h, 0, 1).sum() * h ** 3)
    V0, F0 = _marching_cubes(psi, h, lo)
    V, F, cl = _clean(V0, F0, min_volume)
    c = mesh_checks(V, F, ref_volume)
    method = "padded nudged Lewiner MC + shell clean-up"
    if (fallback == "force" or not topology_ok(c)) and fallback:      # volume alone: report, no remesh
        hf = 0.5 * h
        shp = np.ceil((np.array(psi.shape) - 1) * h / hf).astype(int) + 1
        a, lo_f = _fwn_field(V0, F0, hf, lo, shp)
        V1, F1 = _marching_cubes(a, hf, lo_f)
        V, F, cl = _clean(V1, F1, min_volume)
        c2 = mesh_checks(V, F, ref_volume)
        cl["first_attempt"] = {k: c[k] for k in ("watertight", "winding_consistent", "edges_not_2", "volume_rel_error")}
        c = c2
        method = "fast-winding-number signed distance (h/2) remesh + padded nudged Lewiner MC + shell clean-up (fallback)"
    info = dict(c, **cl, method=method, min_volume_mm3=float(min_volume), nudge_h=NUDGE, h_mm=float(h),
                passed=checks_pass(c), time_s=time.time() - t0)
    return V, F, info


def export_design_mesh(psi, h, lo, path, min_volume=0.5, ref_volume=None):
    """Write the watertight surface of psi to `path` (STL) and verify the written file; returns the info dict."""
    import trimesh
    V, F, info = watertight_mesh(psi, h, lo, min_volume, ref_volume)
    trimesh.Trimesh(V, F, process=False).export(path)
    m = trimesh.load(path, process=True)                                  # STL soup -> exact-position vertex merge
    rc = mesh_checks(m.vertices, m.faces, info.get("ref_volume_mm3"))
    info["reloaded_stl"] = {k: rc[k] for k in ("watertight", "winding_consistent", "edges_not_2", "shells",
                                                "degenerate_faces", "volume_rel_error") if k in rc}
    info["passed"] = bool(info["passed"] and checks_pass(rc))
    return info


# --- run directories ----------------------------------------------------------------------------
def summary_block(info: dict, step: dict | None = None) -> dict:
    """Short `final mesh` record for run_info/summary.json."""
    b = {k: info.get(k) for k in ("passed", "watertight", "winding_consistent", "edges_not_2", "shells", "bodies",
                                  "voids", "volume_mm3", "ref_volume_mm3", "volume_rel_error", "faces",
                                  "dropped_islands", "dropped_islands_mm3", "filled_voids", "filled_voids_mm3",
                                  "method", "min_volume_mm3")}
    b["void volumes mm3 (largest 10)"] = (info.get("void_volumes_mm3") or [])[:10]
    if step is not None:
        b["STEP"] = {k: step.get(k) for k in ("closed_solid", "valid", "shells", "volume_step_mm3", "volume_rel_step",
                                              "triangles_step", "decimation", "method") if k in step}
    return b


def rebuild_psi(run_dir: str, log=print):
    """(Run, psi of the final design (or best candidate if the run kept the solid), role, lightweight info)."""
    from . import config as config_mod, optimise
    from .lightweight import Lightweight
    from .modes import final_spec
    with open(os.path.join(run_dir, "run_info.json"), encoding="utf-8") as f:
        info = json.load(f)
    with open(os.path.join(run_dir, "config_used.json"), encoding="utf-8") as f:
        cfg = json.load(f)
    cfg = config_mod.load(cfg, dict(output_dir=os.path.dirname(run_dir), name=os.path.basename(run_dir)))
    lwi = info.get("lightweight")
    if lwi is None:
        raise SystemExit(f"{run_dir}: not a lightweight run directory")
    r = optimise.Run(cfg)
    r.log = log
    r.setup()
    r.order = [int(i) for i in info["rank_order"]]
    final, _ = final_spec(lwi)
    if final is None:
        return r, None, None, info
    d = Lightweight(r).design(int(final["k"]), float(final["s"]), walls=final.get("walls"))
    psi = r.psi_full(d)
    sel = lwi["selected"]
    vr = r.grid.volume_of(psi) / r.V0_field
    log(f"  rebuilt design k = {final['k']}, s = {final['s']:.4f}: V/V0 {vr:.6f} vs recorded {sel.get('V_ratio')}")
    return r, psi, final["role"], info


def export_run_dir(run_dir: str, step: bool = True) -> dict:
    """Rewrite final_design.stl (+ .step) of a finished lightweight run with the watertight export."""
    from . import geometry, util
    run_dir = os.path.abspath(run_dir)
    logp = os.path.join(run_dir, "export.log")

    def log(msg):
        print(msg, flush=True)
        with open(logp, "a", encoding="utf-8") as f:
            f.write(msg + "\n")
    t0 = time.time()
    log(f"[export] {run_dir}")
    r, psi, role, info = rebuild_psi(run_dir, log)
    lwi = info["lightweight"]
    if psi is None or not lwi.get("accepted"):
        log("  run kept the solid (final design = original STEP): nothing to re-export")
        return {}
    vmin = float(r.cfg["manufacturing"]["void_min_mm3"])
    stl = os.path.join(run_dir, "final_design.stl")
    raw = os.path.join(run_dir, "final_design_raw.stl")
    for a, b in (("final_design.step", "final_design_raw.step"), ("run_info.json", "run_info_raw.json"),
                 ("summary.json", "summary_raw.json")):                  # keep the pre-export files once
        if os.path.isfile(os.path.join(run_dir, a)) and not os.path.isfile(os.path.join(run_dir, b)):
            shutil.copyfile(os.path.join(run_dir, a), os.path.join(run_dir, b))
    if os.path.isfile(stl) and not os.path.isfile(raw):
        shutil.copyfile(stl, raw)
        try:
            import trimesh
            m = trimesh.load(raw, process=True)
            before = mesh_checks(m.vertices, m.faces)
            log("  before: " + json.dumps({k: before[k] for k in ("watertight", "shells", "nonmanifold_edges",
                                                                  "boundary_edges", "degenerate_faces", "volume_mm3")}))
            util.write_json(os.path.join(run_dir, "final_design_raw_checks.json"), before)
        except Exception as e:                                            # record only
            log(f"  before-check failed: {e}")
    mi = export_design_mesh(psi, r.grid.h, r.grid.lo, stl, vmin)
    log("  after: " + json.dumps({k: mi[k] for k in ("passed", "watertight", "winding_consistent", "edges_not_2",
                                                     "shells", "bodies", "voids", "volume_rel_error", "method")}))
    si = None
    if step and r.cfg["export"]["step"]:
        ts = time.time()
        si = geometry.mesh_to_step(stl, os.path.join(run_dir, "final_design.step"),
                                   int(r.cfg["export"]["step_max_triangles"]))
        si["time_s"] = time.time() - ts
        log(f"  STEP: {json.dumps(si)}")
        lwi["step_export"] = si
    info["final_mesh"] = summary_block(mi, si)
    info["final_mesh"]["exported"] = time.strftime("%Y-%m-%d %H:%M:%S")
    util.write_json(os.path.join(run_dir, "run_info.json"), info)
    sp = os.path.join(run_dir, "summary.json")
    if os.path.isfile(sp):                                               # patch in place (report rebuild also adds it)
        with open(sp, encoding="utf-8") as f:
            S = json.load(f)
        S["final mesh"] = info["final_mesh"]
        if "lightweight result" in S and si is not None:
            S["lightweight result"]["STEP export"] = si
        util.write_json(sp, S)
    util.write_json(os.path.join(run_dir, "final_design_checks.json"), dict(mi, step=si))
    log(f"[export] done ({time.time() - t0:.0f} s)")
    return info["final_mesh"]
