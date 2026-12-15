"""Pre-render (decimate / subsample) the study's geometry for the HTML report (build_report.py). CPU only.

Reads the run directories and writes one compact .npz per item to <cache>/geom/ plus <cache>/geom/index.json. Nothing
is recomputed: meshes are decimated (pymeshlab quadric edge collapse) and per-vertex fields are carried over from the
source mesh by nearest-neighbour lookup; mode shapes are random point subsets of modes.npz. Items whose cache file is
newer than every source file are skipped, so a rerun only processes what changed.

Items
  solid_<Part>                 dshell default original.stl (tessellated STEP of the starting solid), ~24 k triangles
  cfield_<run>_<Part>          cshell fields.vtp (outer design surface) with w, kind (0 hollow, 1 closed, 2 mount),
                               stress (von Mises, MPa); 30 k triangles for `default`, 10 k for the other runs
  cfinal_<Part>                cshell default final_design.stl (export, inner void surfaces included), ~60 k triangles
  dfinal_<run>_<Part>          dshell final_design.stl of accepted designs (runs `default`, `rw2_default`), ~60 k triangles
  modes_<tool>_<run>_<Part>    modes.npz of the default runs (and dshell rw2_default): solid and final, 3 modes, <= 5000 points each

Usage:  python prerender.py [--data <root with runs_cshell/ runs_dshell/>] [--cache <dir>] [--workers N] [--force]
Data root defaults to $LWR_DATA, else /projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting.
"""
import argparse
import glob
import json
import os
import time
from multiprocessing import Pool

import numpy as np

PARTS = ["Cantilever", "L-bracket", "MBB"]
DEFAULT_DATA = "/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting"


def newer(out, srcs):
    if not os.path.exists(out):
        return False
    t = os.path.getmtime(out)
    return all(os.path.getmtime(s) <= t for s in srcs if os.path.exists(s))


def decimate(V, F, target):
    """Quadric edge-collapse decimation of (V, F) to ~target triangles. Returns V, F, method string."""
    import pymeshlab
    ms = pymeshlab.MeshSet()
    ms.add_mesh(pymeshlab.Mesh(vertex_matrix=np.asarray(V, float), face_matrix=np.asarray(F, np.int32)))
    ms.meshing_remove_duplicate_vertices()
    ms.meshing_remove_unreferenced_vertices()
    n_in = ms.current_mesh().face_number()
    if n_in > target:
        ms.meshing_decimation_quadric_edge_collapse(targetfacenum=int(target), preservenormal=True,
                                                    preserveboundary=True, planarquadric=True, qualitythr=0.3)
    m = ms.current_mesh()
    return m.vertex_matrix().astype(np.float32), m.face_matrix().astype(np.int32), n_in


def load_stl(path):
    import trimesh
    m = trimesh.load(path, force="mesh", process=False)
    return np.asarray(m.vertices), np.asarray(m.faces)


def job_solid(part, src, out, target=24000):
    V, F = load_stl(src)
    V2, F2, n_in = decimate(V, F, target)
    np.savez_compressed(out, V=V2, F=F2)
    return dict(kind="solid", part=part, src=src, faces_in=int(n_in), faces_out=int(len(F2)))


def job_mesh(kind, tool, run, part, src, out, target):
    V, F = load_stl(src)
    V2, F2, n_in = decimate(V, F, target)
    np.savez_compressed(out, V=V2, F=F2)
    return dict(kind=kind, tool=tool, run=run, part=part, src=src, faces_in=int(n_in), faces_out=int(len(F2)))


def job_field(run, part, src, out, target):
    import pyvista as pv
    from scipy.spatial import cKDTree
    m = pv.read(src).triangulate()
    V = np.asarray(m.points, float)
    F = np.asarray(m.faces).reshape(-1, 4)[:, 1:]
    P = m.point_data
    w = np.asarray(P["w"], float)
    a = np.asarray(P["a"], float)
    r = np.asarray(P["r_MA"], float)
    closed = (np.asarray(P["closed"]) > 0.5) | (a >= r)          # region_map.py / cshell.finalise.area_fracs rule
    kind = np.where(np.asarray(P["passive"]) > 0.5, 2, np.where(closed, 1, 0)).astype(np.uint8)
    stress = np.asarray(P["stress"], float) if "stress" in P.keys() else np.full(len(V), np.nan)
    V2, F2, n_in = decimate(V, F, target)
    j = cKDTree(V).query(V2)[1]
    np.savez_compressed(out, V=V2, F=F2, w=np.where(kind[j] == 0, w[j], np.nan).astype(np.float32),
                        kind=kind[j], stress=stress[j].astype(np.float32))
    return dict(kind="cfield", tool="cshell", run=run, part=part, src=src, faces_in=int(n_in), faces_out=int(len(F2)))


def job_modes(tool, run, part, src, out, npts=5000):
    d = np.load(src, allow_pickle=False)
    rng = np.random.default_rng(0)
    arr = {}
    for case in ("solid", "final"):
        if tool == "dshell":
            if f"{case}_pts" not in d:
                continue
            X = d[f"{case}_pts"]
            phis = [d[k] for k in (f"{case}_phi1", f"{case}_phi2", f"{case}_phi3") if k in d]
            if not phis:
                continue
            Phi = np.stack(phis)
        else:
            if f"{case}_xyz" not in d:
                continue
            X, Phi = d[f"{case}_xyz"], d[f"{case}_phi"]
        idx = np.sort(rng.choice(len(X), min(npts, len(X)), replace=False))
        arr[f"{case}_X"] = np.asarray(X, np.float32)[idx]
        arr[f"{case}_Phi"] = np.asarray(Phi, np.float32)[:3, idx, :]
        arr[f"{case}_npts_in"] = np.array(len(X))
    np.savez_compressed(out, **arr)
    return dict(kind="modes", tool=tool, run=run, part=part, src=src,
                points_in={c: int(arr[f"{c}_npts_in"]) for c in ("solid", "final") if f"{c}_X" in arr},
                points_out={c: int(len(arr[f"{c}_X"])) for c in ("solid", "final") if f"{c}_X" in arr})


def accepted_dshell(rd):
    try:
        S = json.load(open(os.path.join(rd, "summary.json")))
        return bool((S.get("lightweight result") or {}).get("accepted"))
    except Exception:
        return False


def plan(data, cache, force):
    jobs = []
    rc, rdd = os.path.join(data, "runs_cshell", "LWR"), os.path.join(data, "runs_dshell", "LWR")

    for part in PARTS:
        cand = [os.path.join(rdd, "default", part, "original.stl")] + sorted(glob.glob(os.path.join(rdd, "*", part, "original.stl")))
        src = next((c for c in cand if os.path.exists(c)), None)
        if src:
            name = f"solid_{part}"
            out = os.path.join(cache, name + ".npz")
            if force or not newer(out, [src]):
                jobs.append((name, "solid", (part, src, out)))
    for fv in sorted(glob.glob(os.path.join(rc, "*", "*", "fields.vtp"))):
        run, part = fv.split(os.sep)[-3:-1]
        name = f"cfield_{run}_{part}"
        out = os.path.join(cache, name + ".npz")
        if force or not newer(out, [fv]):
            jobs.append((name, "field", (run, part, fv, out, 30000 if run == "default" else 10000)))
    for part in PARTS:
        st = os.path.join(rc, "default", part, "final_design.stl")
        out = os.path.join(cache, f"cfinal_{part}.npz")
        if os.path.exists(st) and (force or not newer(out, [st])):
            jobs.append((f"cfinal_{part}", "mesh", ("cfinal", "cshell", "default", part, st, out, 60000)))
        for drun in ("default", "rw2_default"):
            rd = os.path.join(rdd, drun, part)
            st = os.path.join(rd, "final_design.stl")
            out = os.path.join(cache, f"dfinal_{drun}_{part}.npz")
            if os.path.exists(st) and accepted_dshell(rd) and (force or not newer(out, [st])):
                jobs.append((f"dfinal_{drun}_{part}", "mesh", ("dfinal", "dshell", drun, part, st, out, 60000)))
        for tool, root, run in (("cshell", rc, "default"), ("dshell", rdd, "default"), ("dshell", rdd, "rw2_default")):
            mz = os.path.join(root, run, part, "modes.npz")
            out = os.path.join(cache, f"modes_{tool}_{run}_{part}.npz")
            if os.path.exists(mz) and (force or not newer(out, [mz])):
                jobs.append((f"modes_{tool}_{run}_{part}", "modes", (tool, run, part, mz, out)))
    return jobs


def run_one(job):
    name, fn, args = job
    t0 = time.time()
    try:
        meta = {"solid": job_solid, "field": job_field, "mesh": job_mesh, "modes": job_modes}[fn](*args)
        meta.update(name=name, seconds=round(time.time() - t0, 1), ok=True)
    except Exception as e:  # report and continue: one bad item must not stop the others
        meta = dict(name=name, ok=False, error=repr(e), seconds=round(time.time() - t0, 1))
    print(json.dumps(meta), flush=True)
    return meta


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", default=os.environ.get("LWR_DATA", DEFAULT_DATA))
    ap.add_argument("--cache", default=None)
    ap.add_argument("--workers", type=int, default=max(1, (os.cpu_count() or 2) - 1))
    ap.add_argument("--force", action="store_true")
    a = ap.parse_args()
    cache = a.cache or os.path.join(a.data, "report_cache", "geom")
    os.makedirs(cache, exist_ok=True)
    jobs = plan(a.data, cache, a.force)
    print(f"[prerender] {len(jobs)} items to (re)build -> {cache}", flush=True)
    idx_path = os.path.join(cache, "index.json")
    idx = json.load(open(idx_path)) if os.path.exists(idx_path) else {}
    big = [j for j in jobs if j[1] in ("mesh",)]          # big STLs first so they overlap the small items
    rest = [j for j in jobs if j[1] not in ("mesh",)]
    with Pool(min(a.workers, max(1, len(jobs)))) as pool:
        for meta in pool.imap_unordered(run_one, big + rest):
            if meta.get("ok"):
                idx[meta["name"]] = meta
    json.dump(idx, open(idx_path, "w"), indent=1)
    bad = [j[0] for j in jobs if j[0] not in idx]
    print(f"[prerender] done; {len(idx)} items indexed; failed: {bad or 'none'}", flush=True)


if __name__ == "__main__":
    main()
