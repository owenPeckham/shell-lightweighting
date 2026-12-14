"""Buckling mode shapes of the solid and the final design, with a global / local / BC tag (report page
'buckling_modes'; THEORY §9 page 8; docs/lightweighting/PLAN.md §3.1, §11).

    python -m cshell modes <run_dir> [--n 3] [--eig-tol 1e-4]     ->  <run_dir>/modes.npz, <run_dir>/modes.json

Model: the final phase's PhaseModel on the optimisation grid (no shift), built exactly as `optimise.evaluate` builds it
(same hollow-allowed set H, D_comp, settings, baseline), so λ1 here is the λ1 of summary.json `opt` (checked to 1e-3
relative; `modes.json` check). Only the eigen-solve differs: num_modes ≥ n and eig_tol ≤ --eig-tol, default 1e-4
(shapes need a tighter residual than the λ1 constraint: eigenvector error ~ residual / relative gap, and λ1, λ2 of the
Fusion parts are ~2 % apart). 1e-5 did not converge in 100 block-Krylov iterations on MBB (6.8 M DOF, 41 min).

Tag (shared definition with the dshell report; dshell/modetag.py, THEORY §4.4(c)). For mode φ (K-normalised) the element
modal strain energy is U_e = ½ φ_eᵀ K_e φ_e with K_e = E ρ̂_e K̂ (the penalised element stiffness).
  * local  iff the cross-section distortion share D > modetag.D_CRIT, else global. Elements are mapped to the dshell
           segmentation of the same part (nearest segmentation cell of a dshell run directory: --seg / $CSHELL_MODETAG_SEG,
           arrays.npz + regions.csv); in each strut cross-section (one FE element thick, along the strut skeleton) and
           in each joint and mount a rigid motion is fitted to the element-mean φ (ρ-weighted least squares); D_R = the
           share of region R's ρ-weighted Σ|φ|² not explained by it, D = Σ_R e_R D_R with e_R = R's share of Σ U_e.
           Without a segmentation (dshell not importable, no --seg) the former tag is used with a warning:
           local iff E_v > 0.5 and E_v ≥ 1.5·V_v.
  * E_v, V_v (reported; the former tag, kept as tag_energy). E_v = share of Σ U_e in elements within 3·t_min
           (manufacturing.t_min_mm) of an interior void surface; V_v = share of the material volume (ρ-weighted) in
           the same elements. Interior void (cavity) = elements that lost more than half their material against the
           as-built solid (ρ0_e − ρ_e > 0.5); the distance is from the element centre to the nearest cavity element
           centre minus h_e/2 (≈ the distance to the cavity surface). The solid has no cavity.
  * BC     (additional) if > 50 % lies within capacity.exclude_bc_mm of a clamped node (the K_σ exclusion zone of
           PhaseModel._ksig_mask, computed whether or not that exclusion is switched on).
The energy shares are reported with the tags.

modes.npz: for case in (solid, final): <case>_lam (m,), <case>_void_share, <case>_bc_share, <case>_tag (str),
<case>_vol_share, <case>_D (distortion share; NaN without segmentation), <case>_bc (bool), <case>_xyz (P, 3) surface points of the case's material (ρ ≥ 0.5) on the FE grid (random subset of
at most --max-points), <case>_phi (m, P, 3) the mode at those points (K-normalised, float32); h_e, void_dist_mm,
bc_dist_mm.
"""
from __future__ import annotations

import json
import os
import time

import numpy as np
from scipy import ndimage

SHARE = 0.5                        # E_v > 50 % of the modal strain energy ...
CONCENTRATION = 1.5                # ... and E_v ≥ 1.5 V_v (energy concentrated near voids relative to material)
SCHEMA = "cshell.modes/3"          # /3: cross-section distortion tag (regen_modes.sh re-extracts older modes.json)
SEG_ENV = "CSHELL_MODETAG_SEG"     # dshell run directory (or root of <part>/ dirs) with the part's segmentation


# ---------------------------------------------------------------------------------------------------------------------
# classifier (pure, CPU-testable)
# ---------------------------------------------------------------------------------------------------------------------
def classify(U, near_void, near_bc, vol=None, share: float = SHARE, conc: float = CONCENTRATION) -> dict:
    """Tag of one mode from its element energies U (≥ 0), the element masks near_void / near_bc (bool, same length)
    and the element material volumes vol (ρ-weighted; None = equal): {void_share (E_v), vol_share (V_v),
    concentration (E_v/V_v), bc_share, tag ('local' iff E_v > share and E_v ≥ conc·V_v, else 'global'), bc, label}."""
    U = np.asarray(U, float)
    nvm = np.asarray(near_void, bool)
    w = np.ones_like(U) if vol is None else np.asarray(vol, float)
    tot, wt = float(U.sum()), float(w.sum())
    fv = float(U[nvm].sum() / tot) if tot > 0 else 0.0
    vv = float(w[nvm].sum() / wt) if wt > 0 else 0.0
    fb = float(U[np.asarray(near_bc, bool)].sum() / tot) if tot > 0 else 0.0
    tag = "local" if (fv > share and fv >= conc * vv) else "global"
    bc = fb > share
    return dict(void_share=fv, vol_share=vv, concentration=fv / vv if vv > 0 else None, bc_share=fb, tag=tag,
                tag_energy=tag, bc=bool(bc), label=tag + (", BC" if bc else ""))


def cavity_mask(rho_design, rho_solid, thr: float = 0.5) -> np.ndarray:
    """Interior void elements: material lost against the as-built solid exceeds `thr` (dense element arrays)."""
    return (np.asarray(rho_solid, float) - np.asarray(rho_design, float)) > thr


def near_mask(src, h: float, dist_mm: float) -> np.ndarray:
    """Elements whose centre lies within dist_mm (+ h/2, i.e. of the source element surfaces) of any `src` element
    (3D bool array). All False when src is empty."""
    src = np.asarray(src, bool)
    if not src.any():
        return np.zeros(src.shape, bool)
    d = ndimage.distance_transform_edt(~src) * h
    return d - 0.5 * h <= dist_mm


def bc_mask(fixed, h: float, dist_mm: float) -> np.ndarray:
    """Elements within dist_mm of a clamped node: PhaseModel._ksig_mask's region (node-grid dilation by
    ceil(dist/h), element = its min-corner node). fixed: (nx, ny, nz, 3) or (nx, ny, nz) bool on the node grid."""
    f = np.asarray(fixed, bool)
    if f.ndim == 4:
        f = f.any(-1)
    r = int(np.ceil(dist_mm / h))
    return ndimage.binary_dilation(f, iterations=r)[:-1, :-1, :-1] if r > 0 else f[:-1, :-1, :-1]


def surface_nodes(mat) -> np.ndarray:
    """Dense node indices (flat, node box = element box + 1) touching both a material and a non-material element."""
    M = np.pad(np.asarray(mat, bool), 1)
    nx, ny, nz = (s - 1 for s in M.shape)
    cnt = np.zeros((nx, ny, nz), np.int8)
    for a in (0, 1):
        for b in (0, 1):
            for c in (0, 1):
                cnt += M[a:a + nx, b:b + ny, c:c + nz]
    return np.flatnonzero((cnt > 0) & (cnt < 8))


def elem_mean(phi_nodes, node_dense, node_shape, elem_dense) -> np.ndarray:
    """Element-mean displacement (mean of the 8 corner nodes) of the active elements; phi_nodes (n_active_nodes, 3)
    in node_dense order, dense node box node_shape = element box + 1."""
    ns = tuple(int(n) for n in node_shape)
    U = np.zeros((int(np.prod(ns)), 3))
    U[np.asarray(node_dense)] = np.asarray(phi_nodes, float)
    U = U.reshape(ns + (3,))
    ex, ey, ez = (n - 1 for n in ns)
    out = np.zeros((ex, ey, ez, 3))
    for a in (0, 1):
        for b in (0, 1):
            for c in (0, 1):
                out += U[a:a + ex, b:b + ey, c:c + ez]
    return (out / 8.0).reshape(-1, 3)[np.asarray(elem_dense)]


def distortion_setup(seg_path, part, xc, h_sec: float, rho=None, log=print):
    """Region map and strut-section groups of the active elements (centres xc) from a dshell segmentation, or None
    (with a warning) when dshell.modetag or the segmentation is unavailable, or the frames do not match."""
    seg_path = seg_path or os.environ.get(SEG_ENV)
    try:
        from dshell import modetag
    except ImportError as e:                                           # cshell runs without dshell
        log(f"[modes] WARNING: dshell.modetag not importable ({e}): former energy tag (E_v, V_v) used")
        return None
    if not seg_path:
        log(f"[modes] WARNING: no dshell segmentation (--seg or ${SEG_ENV}): former energy tag (E_v, V_v) used")
        return None
    try:
        seg = modetag.load_segmentation(seg_path, part)
    except (OSError, KeyError) as e:
        log(f"[modes] WARNING: segmentation {seg_path} ({part}) unusable ({e}): former energy tag (E_v, V_v) used")
        return None
    region, dist = modetag.map_cells(seg, xc)
    mat = np.ones(len(xc), bool) if rho is None else np.asarray(rho) >= 0.5
    dmed = float(np.median(dist[mat])) if mat.any() else float("inf")
    if not dmed <= 2.0 * seg["h"]:
        log(f"[modes] WARNING: material elements lie {dmed:.3g} mm (median) from the segmentation {seg['dir']} "
            f"(> 2 h_seg = {2 * seg['h']:.3g} mm; another part or frame?): former energy tag (E_v, V_v) used")
        return None
    groups = modetag.cell_groups(xc, region, seg["kinds"], seg["skel_pts"], seg["skel_region"], h_sec)
    log(f"[modes] distortion tag: segmentation {seg['dir']} ({len(seg['kinds'])} regions, median element distance "
        f"{dmed:.3g} mm), {int(groups.max()) + 1} rigid-fit groups, D_crit {modetag.D_CRIT:g}")
    return dict(mod=modetag, region=region, groups=groups, kinds=seg["kinds"], xc=xc, dir=seg["dir"],
                median_dist_mm=dmed, h_sec=float(h_sec))


# ---------------------------------------------------------------------------------------------------------------------
# extraction (GPU path: the optimiser's model)
# ---------------------------------------------------------------------------------------------------------------------
def _case(model, fe, rho_dense, cav, nbc, n: int, max_points: int, rng_seed: int = 0, seg=None, part=None,
          rho_solid=None, log=print) -> dict:
    """Modes of one FE evaluation `fe` (model.fe holds its factor and ρ̂): λ, energy shares, tags, surface points.
    seg/part: segmentation for the distortion tag (distortion_setup; mapped on this evaluation's active set)."""
    from .fe_sparse import _host
    g = model.grid_fe
    ed = np.asarray(g.elem_dense)                       # the active set of this evaluation (rebuilt per design)
    xc = np.asarray(model.origin, float)[None, :] + model.h_e * (np.stack(np.unravel_index(ed, model.elem_shape), 1) + 0.5)
    dset = distortion_setup(seg, part, xc, model.h_e,
                            rho=None if rho_solid is None else np.asarray(rho_solid).reshape(-1)[ed], log=log)
    mu = np.asarray(fe.get("mu_all") or [], float)
    modes = fe.get("modes")
    m = min(n, mu.size, 0 if modes is None else int(modes.shape[1]))
    order = np.argsort(-mu)[:m]                         # most critical (largest μ) first
    nv = cav.reshape(-1)[g.elem_dense]
    nb = nbc.reshape(-1)[g.elem_dense]
    rows, phis = [], []
    for k in order:
        phi = modes[:, int(k)]
        U = 0.5 * model.fe.element_bilinear(phi, phi, solid=False)
        w = np.asarray(fe["rho_active"], float)
        r = classify(U, nv, nb, vol=w)
        ph = _host(phi).reshape(-1, 3)
        if dset is not None:
            d = dset["mod"].distortion(elem_mean(ph, g.node_dense, model.node_shape, g.elem_dense), np.asarray(U, float),
                                       w, dset["region"], dset["groups"], dset["xc"], dset["kinds"])
            r.update(tag=d["tag"], label=d["tag"] + (", BC" if r["bc"] else ""), D=d["D"], top_region=d["top_region"],
                     top_kind=d["top_kind"], top_energy_share=d["top_energy_share"], top_D=d["top_D"],
                     region_D=d["regions"])
        else:
            r.update(D=None)
        r.update(j=len(rows) + 1, mu=float(mu[k]), lam=float(1.0 / mu[k]), energy=float(U.sum()))
        rows.append(r)
        phis.append(ph)
    # surface points of this case's material (ρ ≥ 0.5) on the FE node grid
    sn = surface_nodes(np.asarray(rho_dense).reshape(model.elem_shape) >= 0.5)
    lut = np.full(int(np.prod(model.node_shape)), -1, np.int64)
    lut[np.asarray(g.node_dense)] = np.arange(len(g.node_dense))
    act = lut[sn]
    sn, act = sn[act >= 0], act[act >= 0]
    if len(sn) > max_points:
        sel = np.sort(np.random.default_rng(rng_seed).choice(len(sn), max_points, replace=False))
        sn, act = sn[sel], act[sel]
    ijk = np.stack(np.unravel_index(sn, model.node_shape), 1)
    xyz = (np.asarray(model.origin, float)[None, :] + model.h_e * ijk).astype(np.float32)
    phi_p = np.stack([p[act] for p in phis]).astype(np.float32) if phis else np.zeros((0, len(sn), 3), np.float32)
    return dict(rows=rows, xyz=xyz, phi=phi_p, n_retained=int(mu.size), converged=bool(fe.get("eig_converged", True)), dset=dset,
                eig_iters=int(fe.get("eig_iters", 0)))


def _rel(a, b):
    try:
        a, b = float(a), float(b)
        return abs(a - b) / abs(b) if np.isfinite(a) and np.isfinite(b) and b != 0 else None
    except (TypeError, ValueError):
        return None


def extract(run_dir: str, *, ctx=None, design: dict | None = None, out_dir: str | None = None, n: int = 3,
            eig_tol: float = 1e-4, max_points: int = 150000, rel_tol: float = 1e-3, ref: dict | None = None,
            seg: str | None = None, log=print) -> dict:
    """Write modes.npz / modes.json for the run in `run_dir` (module docstring); return the modes.json dict.
    design: {xi, hollow, D_comp} (finalise passes its own); default load_design(run_dir, opt.start, last phase).
    ref: the score the λ1 check compares with (default summary.json `opt`; finalise passes its fresh `opt`).
    seg: dshell run directory (or root of <part>/ dirs) with the part's segmentation for the distortion tag (default
    $CSHELL_MODETAG_SEG; none: former energy tag with a warning)."""
    import dataclasses
    from .finalise import load_config, _free_device
    from .optimise import Context, PhaseModel, load_design
    t0 = time.time()
    run_dir = os.path.abspath(run_dir)
    out_dir = os.path.abspath(out_dir or run_dir)
    cfg = load_config(run_dir)
    try:
        S = json.load(open(os.path.join(run_dir, "summary.json")))
    except (OSError, ValueError):
        S = {}
    opt = ref if ref is not None else (S.get("opt") or {})
    last = len(cfg["grid"]["phases"]) - 1
    if design is None:
        design = load_design(run_dir, opt.get("start") or "solid", last)
    xi, hollow, D_comp = np.asarray(design["xi"], float), design.get("hollow"), float(design["D_comp"])
    if ctx is None:
        ctx = Context(cfg, log=log)
    _free_device()
    model = PhaseModel(ctx, last, D_comp, log, hollow=hollow)     # = optimise.evaluate's model (shift None)
    try:
        st = model.settings(1.0)
        base = model.baseline(st)                                  # c*, λ*, λ1,0 as in evaluate
        st_t = dataclasses.replace(st, buckling=True, num_modes=max(int(n), int(st.num_modes)),
                                   eig_tol=min(float(st.eig_tol), float(eig_tol)))
        nv = ctx.surf.n_vertices
        rho_d = np.asarray(model.dm.rho(model.dm.forward(xi[:nv], xi[nv:], as_built=True)))
        rho_s = np.asarray(model.rho0)
        t_min = float(cfg["manufacturing"]["t_min_mm"])
        dv, db = 3.0 * t_min, float(cfg["capacity"]["exclude_bc_mm"])
        nbc = bc_mask(model.fixed, model.h_e, db).reshape(-1)
        out = {}
        for case, rho in (("solid", rho_s), ("final", rho_d)):
            cav = cavity_mask(rho, rho_s).reshape(model.elem_shape) if case == "final" else \
                np.zeros(model.elem_shape, bool)
            near = near_mask(cav, model.h_e, dv)
            fe = model.fe_eval(rho, st_t, base, base["c"])
            out[case] = _case(model, fe, rho, near, nbc, n, max_points, seg=seg, part=cfg.get("name"), rho_solid=rho_s,
                              log=log)
            dset = out[case].pop("dset")
            out[case].update(cavity_elements=int(cav.sum()), C=float(fe["C"]))
            log(f"[modes] {case}: " + "; ".join(f"λ{r['j']} {r['lam']:.5g} ({r['label']}, D {r['D'] if r['D'] is None else round(r['D'], 3)}, E_v {r['void_share']:.0%}, "
                                                f"V_v {r['vol_share']:.0%}, {r['bc_share']:.0%} near BCs)" for r in out[case]["rows"]))
    finally:
        model.release()
        _free_device()
    lam1 = out["final"]["rows"][0]["lam"] if out["final"]["rows"] else None
    lam1_0 = out["solid"]["rows"][0]["lam"] if out["solid"]["rows"] else None
    chk = dict(lam1_modes=lam1, lam1_summary=opt.get("lam1"), rel_lam1=_rel(lam1, opt.get("lam1")),
               lam1_0_modes=lam1_0, lam1_0_summary=opt.get("lam1_0"), rel_lam1_0=_rel(lam1_0, opt.get("lam1_0")),
               lam1_0_baseline=float(base.get("lam1_0", np.nan)), rel_tol=rel_tol)
    rels = [v for v in (chk["rel_lam1"], chk["rel_lam1_0"]) if v is not None]
    chk["consistent"] = bool(max(rels) <= rel_tol) if rels else None
    lam_star = base.get("lam_star")
    J = dict(schema=SCHEMA, name=cfg.get("name"), phase=last, h_e=model.h_e, n=int(n),
             eig_tol=st_t.eig_tol, num_modes=st_t.num_modes, void_dist_mm=dv, bc_dist_mm=db, share=SHARE,
             concentration=CONCENTRATION,
             lam_star=lam_star, lam_star_mode=base.get("lam_star_mode"),
             lam1_ratio=(lam1 / lam_star) if lam1 and lam_star else None,
             definition=((f"local iff D > {dset['mod'].D_CRIT:g}: " + dset["mod"].DEFINITION if dset is not None else
                          "local iff E_v > 0.5 and E_v >= 1.5 V_v, else global (former energy tag: no segmentation)")
                         + "; U_e = 1/2 phi_e^T K_e phi_e; E_v = share of sum U_e within 3 t_min of a cavity (rho0 - rho "
                         "> 0.5), V_v = rho-weighted material volume share there (tag_energy: local iff E_v > 0.5 and "
                         "E_v >= 1.5 V_v); BC if > 50 % of the energy within exclude_bc_mm of a clamped node"),
             tag_rule="distortion" if dset is not None else "energy",
             D_crit=dset["mod"].D_CRIT if dset is not None else None,
             segmentation=None if dset is None else dict(dir=dset["dir"], median_dist_mm=dset["median_dist_mm"],
                                                         h_sec_mm=dset["h_sec"], schema=dset["mod"].SCHEMA),
             check=chk, seconds=time.time() - t0,
             **{c: dict(rows=out[c]["rows"], n_retained=out[c]["n_retained"], converged=out[c]["converged"],
                        eig_iters=out[c]["eig_iters"], cavity_elements=out[c]["cavity_elements"], C=out[c]["C"],
                        n_points=int(len(out[c]["xyz"]))) for c in out})
    arrs = dict(h_e=model.h_e, void_dist_mm=dv, bc_dist_mm=db)
    for c in out:
        R = out[c]["rows"]
        arrs.update({f"{c}_lam": np.array([r["lam"] for r in R]), f"{c}_void_share": np.array([r["void_share"] for r in R]),
                     f"{c}_bc_share": np.array([r["bc_share"] for r in R]),
                     f"{c}_vol_share": np.array([r["vol_share"] for r in R]), f"{c}_tag": np.array([r["tag"] for r in R]),
                     f"{c}_D": np.array([np.nan if r.get("D") is None else r["D"] for r in R]),
                     f"{c}_bc": np.array([r["bc"] for r in R], bool), f"{c}_xyz": out[c]["xyz"],
                     f"{c}_phi": out[c]["phi"]})
    os.makedirs(out_dir, exist_ok=True)
    np.savez_compressed(os.path.join(out_dir, "modes.npz"), **arrs)
    with open(os.path.join(out_dir, "modes.json"), "w") as f:
        json.dump(J, f, indent=1, default=float)
    log(f"[modes] λ1 {lam1} vs summary {opt.get('lam1')} (rel {chk['rel_lam1']}), solid λ1 {lam1_0} vs "
        f"{opt.get('lam1_0')} (rel {chk['rel_lam1_0']}): consistent {chk['consistent']}; {J['seconds']:.0f} s")
    return J


def first_mode(J: dict | None) -> dict | None:
    """summary.json `buckling_modes` entry from a modes.json dict: λ1, λ1/λ*, tag and shares of the final design's
    first mode (and the solid's)."""
    if not J or not (J.get("final") or {}).get("rows"):
        return None
    r = J["final"]["rows"][0]
    s = ((J.get("solid") or {}).get("rows") or [{}])[0]
    return dict(lam1=r["lam"], lam1_ratio=J.get("lam1_ratio"), tag=r["label"], D=r.get("D"), void_share=r["void_share"],
                vol_share=r.get("vol_share"), concentration=r.get("concentration"),
                bc_share=r["bc_share"], solid_lam1=s.get("lam"), solid_tag=s.get("label"),
                consistent=(J.get("check") or {}).get("consistent"), file="modes.json")
