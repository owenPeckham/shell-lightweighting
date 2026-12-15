"""
Global / local buckling-mode tag from cross-section distortion (shared by dshell.modes and cshell.modes).

A global mode moves each cross-section of a strut (approximately) rigidly: Euler bow, sway, twist of a closed section.
A local mode distorts the cross-section on a short wavelength: wall or plate buckling (cshell THEORY §4.4(c)). Where
the energy of the mode sits cannot separate the two in a thin-walled strut (all of its material is near the void), so
the tag uses the kinematics of the section instead.

Definition. Cells c carry a material weight w_c (fill or density), a centre x_c, the cell-mean modal displacement
phi_c and the modal strain energy U_c. Cells are grouped by region of the dshell segmentation (mounts, joints, struts):
  * strut: sliced along its skeleton into sections of thickness h_sec (the FE cell size); the section coordinate of a
    cell is the arc length of its nearest skeleton point of the strut plus the offset along the local tangent (a strut
    with fewer than 3 skeleton points, or a disconnected skeleton, is sliced along the principal axis of its cells);
  * joint, mount (and any other label): one group per region.
In each group g a rigid motion u(x) = a + theta x (x - xbar_g) (6 unknowns) is fitted to phi by weighted least squares;
the residual r_c = |phi_c - u(x_c)|^2. Per region R
    D_R = sum_{c in R} w_c r_c / sum_{c in R} w_c |phi_c|^2      (0 = every section rigid, 1 = no rigid content)
and the distortion share of the mode
    D = sum_R e_R D_R,     e_R = sum_{c in R} U_c / sum_c U_c    (the region's share of the modal strain energy).
local iff D > D_CRIT, else global (calibrated in tests/dshell/test_modetag.py; module constant below).

Pure numpy/scipy; no FE or geometry dependencies (cshell imports this module optionally).
"""
from __future__ import annotations

import numpy as np

D_CRIT = 0.3            # calibration (tests/dshell/test_modetag.py, modes 1-3): global 0.000, local >= 0.540
SCHEMA = "modetag/1"
DEFINITION = ("D = sum_R e_R D_R; D_R = sum w |phi - u_rigid|^2 / sum w |phi|^2 over region R's cells, u_rigid fitted "
              "per cross-section (struts: sections of one FE cell along the skeleton) or per region (joints, mounts); "
              "e_R = region's share of the modal strain energy U_e = 1/2 phi_e^T K_e phi_e; local iff D > D_crit")


# ---------------------------------------------------------------------------------------------------------------------
# rigid fit per group (vectorised normal equations)
# ---------------------------------------------------------------------------------------------------------------------
def rigid_residual(x, u, w, group) -> np.ndarray:
    """Per-point squared residual |u - (a_g + theta_g x (x - xbar_g))|^2 of the weighted least-squares rigid motion of
    each group g (labels: any ints). x, u: (n, 3); w: (n,) >= 0."""
    x = np.asarray(x, float)
    u = np.asarray(u, float)
    w = np.asarray(w, float)
    _, g = np.unique(np.asarray(group), return_inverse=True)
    G = int(g.max()) + 1 if len(g) else 0
    if G == 0:
        return np.zeros(0)
    W = np.bincount(g, w, G)
    Ws = np.where(W > 0, W, 1.0)
    xb = np.stack([np.bincount(g, w * x[:, k], G) for k in range(3)], 1) / Ws[:, None]
    d = x - xb[g]
    # A_i = [I3, -[d]_x]  (theta x d = -[d]_x theta)
    A = np.zeros((len(x), 3, 6))
    A[:, 0, 0] = A[:, 1, 1] = A[:, 2, 2] = 1.0
    A[:, 0, 4], A[:, 0, 5] = d[:, 2], -d[:, 1]
    A[:, 1, 3], A[:, 1, 5] = -d[:, 2], d[:, 0]
    A[:, 2, 3], A[:, 2, 4] = d[:, 1], -d[:, 0]
    M = np.zeros((G, 6, 6))
    b = np.zeros((G, 6))
    np.add.at(M, g, w[:, None, None] * np.einsum("nki,nkj->nij", A, A))
    np.add.at(b, g, w[:, None] * np.einsum("nki,nk->ni", A, u))
    # rank-deficient groups (1-2 points, collinear points): minimum-norm solution, residual still the projection error
    scale = np.maximum(np.abs(M).max((1, 2)), 1e-300)
    p = np.einsum("gij,gj->gi", np.linalg.pinv(M / scale[:, None, None], rcond=1e-10), b / scale[:, None])
    res = u - np.einsum("nki,ni->nk", A, p[g])
    return np.einsum("nk,nk->n", res, res)


# ---------------------------------------------------------------------------------------------------------------------
# strut sections
# ---------------------------------------------------------------------------------------------------------------------
def _arc_coordinates(sp):
    """Arc length along a skeleton point cloud (geodesic over the nearest-neighbour graph from one end) and unit
    tangents oriented with increasing arc length; None if the graph is disconnected or too small."""
    from scipy.sparse import csr_matrix
    from scipy.sparse.csgraph import dijkstra
    from scipy.spatial import cKDTree
    n = len(sp)
    if n < 3:
        return None
    kt = cKDTree(sp)
    dnn = kt.query(sp, k=2)[0][:, 1]
    rad = 1.75 * float(np.median(dnn))
    pairs = kt.query_pairs(rad, output_type="ndarray")
    if len(pairs) == 0:
        return None
    lens = np.linalg.norm(sp[pairs[:, 0]] - sp[pairs[:, 1]], axis=1)
    Gm = csr_matrix((np.r_[lens, lens], (np.r_[pairs[:, 0], pairs[:, 1]], np.r_[pairs[:, 1], pairs[:, 0]])), (n, n))
    d0 = dijkstra(Gm, indices=0)
    if not np.isfinite(d0).all():
        return None
    s = dijkstra(Gm, indices=int(np.argmax(d0)))              # from one end of the path
    tan = np.zeros_like(sp)
    med = float(np.median(dnn))
    for i in range(n):
        nb = kt.query_ball_point(sp[i], 3.0 * med)
        if len(nb) < 2:
            tan[i] = (1.0, 0.0, 0.0)
            continue
        q = sp[nb] - sp[nb].mean(0)
        t = np.linalg.svd(q, full_matrices=False)[2][0]
        if np.dot(s[nb] - s[i], (sp[nb] - sp[i]) @ t) < 0:
            t = -t
        tan[i] = t
    return s, tan


def strut_sections(xc, sp, h_sec: float) -> np.ndarray:
    """Section index of each cell centre xc (n, 3) of one strut with skeleton points sp (m, 3)."""
    from scipy.spatial import cKDTree
    arc = _arc_coordinates(np.asarray(sp, float)) if sp is not None and len(sp) >= 3 else None
    if arc is None:                                            # straight-strut fallback: principal axis of the cells
        c = xc - xc.mean(0)
        t = np.linalg.svd(c, full_matrices=False)[2][0] if len(xc) > 2 else np.array([1.0, 0.0, 0.0])
        s_c = c @ t
    else:
        s, tan = arc
        _, j = cKDTree(sp).query(xc)
        s_c = s[j] + np.einsum("ni,ni->n", xc - sp[j], tan[j])
    return np.floor((s_c - s_c.min()) / float(h_sec)).astype(np.int64)


def cell_groups(xc, region, kinds: dict, skel_pts, skel_region, h_sec: float) -> np.ndarray:
    """Group id per cell: strut cells by (region, section), all other cells by region."""
    region = np.asarray(region, np.int64)
    grp = region * 0
    nxt = 0
    skel_pts = None if skel_pts is None else np.asarray(skel_pts, float)
    skel_region = None if skel_region is None else np.asarray(skel_region, np.int64)
    for rid in np.unique(region):
        idx = np.where(region == rid)[0]
        if kinds.get(int(rid)) == "strut" and len(idx) > 3:
            sp = skel_pts[skel_region == rid] if skel_pts is not None else None
            sec = strut_sections(xc[idx], sp, h_sec)
            _, inv = np.unique(sec, return_inverse=True)
            grp[idx] = nxt + inv
            nxt += int(inv.max()) + 1
        else:
            grp[idx] = nxt
            nxt += 1
    return grp


# ---------------------------------------------------------------------------------------------------------------------
# distortion share of one mode
# ---------------------------------------------------------------------------------------------------------------------
def distortion(u, energy, w, region, groups, xc, kinds: dict | None = None, d_crit: float = D_CRIT) -> dict:
    """Distortion share D of one mode (module docstring). u: (n, 3) cell-mean modal displacement; energy: (n,) U_c;
    w: (n,) material weights; region: (n,) region ids; groups: from cell_groups; xc: (n, 3) cell centres.
    Returns {D, tag, top_region, top_kind, top_energy_share, top_D, regions: [{id, kind, e, D}] (e >= 1 %)}."""
    u = np.asarray(u, float)
    e = np.clip(np.asarray(energy, float), 0.0, None)
    w = np.asarray(w, float)
    region = np.asarray(region, np.int64)
    r = rigid_residual(xc, u, w, groups)
    nrm = np.einsum("nk,nk->n", u, u)
    ids, inv = np.unique(region, return_inverse=True)
    R = len(ids)
    num = np.bincount(inv, w * r, R)
    den = np.bincount(inv, w * nrm, R)
    DR = np.where(den > 0, num / np.where(den > 0, den, 1.0), 0.0)
    ER = np.bincount(inv, e, R)
    tot = float(ER.sum())
    eR = ER / tot if tot > 0 else np.full(R, 1.0 / max(R, 1))
    D = float(np.clip((eR * DR).sum(), 0.0, 1.0))
    top = int(np.argmax(eR)) if R else 0
    kinds = kinds or {}
    rows = [dict(id=int(ids[i]), kind=kinds.get(int(ids[i]), "unassigned"), e=float(eR[i]), D=float(DR[i]))
            for i in np.argsort(-eR) if eR[i] >= 0.01]
    return dict(D=D, tag="local" if D > d_crit else "global", d_crit=float(d_crit), top_region=int(ids[top]) if R else None,
                top_kind=kinds.get(int(ids[top]), "unassigned") if R else None,
                top_energy_share=float(eR[top]) if R else None, top_D=float(DR[top]) if R else None, regions=rows)


# ---------------------------------------------------------------------------------------------------------------------
# segmentation from a dshell run directory (for cshell: same part, same STEP frame)
# ---------------------------------------------------------------------------------------------------------------------
def load_segmentation(path: str, part: str | None = None) -> dict:
    """{xyz, label, skel_pts, skel_region, kinds, h, dir} from a dshell run directory holding arrays.npz (seg_xyz,
    seg_label, skel_pts, skel_region) and regions.csv (id, kind). `path` may also be a root containing <part>/."""
    import csv
    import os
    d = path
    if not os.path.isfile(os.path.join(d, "arrays.npz")) and part:
        d = os.path.join(path, part)
    z = np.load(os.path.join(d, "arrays.npz"))
    need = ("seg_xyz", "seg_label", "skel_pts", "skel_region")
    miss = [k for k in need if k not in z.files]
    if miss:
        raise KeyError(f"{d}/arrays.npz lacks {miss}")
    with open(os.path.join(d, "regions.csv"), newline="") as f:
        kinds = {int(r["id"]): r["kind"] for r in csv.DictReader(f)}
    xyz = z["seg_xyz"].astype(float)
    u = np.unique(np.round(xyz[:, 0], 6))
    h = float(np.min(np.diff(u))) if len(u) > 1 else 1.0
    return dict(xyz=xyz, label=z["seg_label"].astype(np.int64), skel_pts=z["skel_pts"].astype(float),
                skel_region=z["skel_region"].astype(np.int64), kinds=kinds, h=h, dir=os.path.abspath(d))


def map_cells(seg: dict, xc) -> tuple[np.ndarray, np.ndarray]:
    """Region of each cell centre xc: the label of the nearest segmentation cell; also the distance (mm)."""
    from scipy.spatial import cKDTree
    dist, j = cKDTree(seg["xyz"]).query(np.asarray(xc, float))
    return seg["label"][j], dist
