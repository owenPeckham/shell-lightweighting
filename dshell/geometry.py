"""
STEP import (OpenCascade via OCP), face table, face selection and tessellation.
"""
from __future__ import annotations

import numpy as np

from OCP.STEPControl import STEPControl_Reader
from OCP.IFSelect import IFSelect_RetDone
from OCP.TopExp import TopExp_Explorer
from OCP.TopAbs import TopAbs_FACE, TopAbs_SOLID, TopAbs_REVERSED
from OCP.TopoDS import TopoDS
from OCP.BRepMesh import BRepMesh_IncrementalMesh
from OCP.BRep import BRep_Tool
from OCP.TopLoc import TopLoc_Location
from OCP.GProp import GProp_GProps
from OCP.BRepGProp import BRepGProp
from OCP.BRepAdaptor import BRepAdaptor_Surface
from OCP.BRepCheck import BRepCheck_Analyzer

ANALYTIC = ("Plane", "Cylinder", "Cone", "Sphere", "Torus")


def load_step(path: str):
    r = STEPControl_Reader()
    if r.ReadFile(path) != IFSelect_RetDone:
        raise IOError(f"could not read STEP file: {path}")
    r.TransferRoots()
    shape = r.OneShape()
    n_solids, e = 0, TopExp_Explorer(shape, TopAbs_SOLID)
    while e.More():
        n_solids += 1
        e.Next()
    if n_solids == 0:
        raise ValueError(f"{path}: no solid body found")
    return shape


def faces(shape) -> list:
    out, e = [], TopExp_Explorer(shape, TopAbs_FACE)
    while e.More():
        out.append(TopoDS.Face(e.Current()))
        e.Next()
    return out


def volume(shape) -> float:
    g = GProp_GProps()
    BRepGProp.VolumeProperties_s(shape, g)
    return g.Mass()


def area(shape) -> float:
    g = GProp_GProps()
    BRepGProp.SurfaceProperties_s(shape, g)
    return g.Mass()


def is_valid(shape) -> bool:
    return bool(BRepCheck_Analyzer(shape).IsValid())


def face_table(shape) -> list[dict]:
    """One dict per face: id, type, area, centroid; plane: outward normal; cylinder: radius, axis."""
    rows = []
    for i, f in enumerate(faces(shape)):
        g = GProp_GProps()
        BRepGProp.SurfaceProperties_s(f, g)
        c = g.CentreOfMass()
        a = BRepAdaptor_Surface(f)
        t = str(a.GetType()).split(".")[-1].replace("GeomAbs_", "")
        row = dict(id=i, type=t, area=float(g.Mass()), centroid=[c.X(), c.Y(), c.Z()])
        if t == "Plane":
            n = a.Plane().Axis().Direction()
            s = -1.0 if f.Orientation() == TopAbs_REVERSED else 1.0
            row["normal"] = [s * n.X(), s * n.Y(), s * n.Z()]
        elif t == "Cylinder":
            cy = a.Cylinder()
            d = cy.Axis().Direction()
            p = cy.Axis().Location()
            row["radius"] = float(cy.Radius())
            row["axis"] = [d.X(), d.Y(), d.Z()]
            row["axis_point"] = [p.X(), p.Y(), p.Z()]
        rows.append(row)
    return rows


def select_faces(table: list[dict], sel: dict) -> list[int]:
    """Face ids matching one selector (see config.py)."""
    t = sel.get("type", "ids")
    if t == "ids":
        ids = [int(i) for i in sel["ids"]]
        bad = [i for i in ids if i < 0 or i >= len(table)]
        if bad:
            raise ValueError(f"face ids out of range: {bad}")
        return ids
    if t == "cylinder":
        tol = float(sel.get("tol", 0.05))
        out = [r["id"] for r in table if r["type"] == "Cylinder" and abs(r["radius"] - float(sel["radius"])) <= tol]
    elif t == "plane":
        n = np.asarray(sel["normal"], float)
        n /= np.linalg.norm(n)
        cosmin = np.cos(np.radians(float(sel.get("tol_deg", 2.0))))
        out = [r["id"] for r in table if r["type"] == "Plane" and np.dot(r["normal"], n) >= cosmin]
    elif t == "faceted_cylinder":       # a bore in a faceted STEP: planar facets on the cylinder given by axis, point, radius
        ax = np.asarray(sel["axis"], float) / np.linalg.norm(sel["axis"])
        tol, cosmax = float(sel.get("tol", 0.15)), np.sin(np.radians(float(sel.get("tol_deg", 10.0))))
        rows = [r for r in table if r["type"] == "Plane" and abs(np.dot(r["normal"], ax)) <= cosmax]
        d = np.array([r["centroid"] for r in rows]).reshape(-1, 3) - np.asarray(sel["point"], float)
        dist = np.linalg.norm(d - np.outer(d @ ax, ax), axis=1)
        out = [r["id"] for r, q in zip(rows, dist) if abs(q - float(sel["radius"])) <= tol]
    else:
        raise ValueError(f"unknown face selector type: {t}")
    box = sel.get("box") or {}
    for ax, key in enumerate("xyz"):
        if key in box:
            lo, hi = box[key]
            out = [i for i in out if lo <= table[i]["centroid"][ax] <= hi]
    if t == "plane" and sel.get("extreme") and out:
        n = np.asarray(sel["normal"], float) / np.linalg.norm(sel["normal"])
        pos = np.array([np.dot(table[i]["centroid"], n) for i in out])
        out = [i for i, p in zip(out, pos) if p >= pos.max() - float(sel.get("extreme_tol", 0.5))]
    return out


def tessellate(shape, lin: float = 0.02, ang: float = 0.2):
    """Watertight triangulation: vertices (n, 3), triangles (m, 3), face id per triangle (m,)."""
    BRepMesh_IncrementalMesh(shape, lin, False, ang, True)
    V, T, F, off = [], [], [], 0
    for fi, f in enumerate(faces(shape)):
        loc = TopLoc_Location()
        tri = BRep_Tool.Triangulation_s(f, loc)
        if tri is None:
            continue
        trsf = loc.Transformation()
        for i in range(1, tri.NbNodes() + 1):
            p = tri.Node(i).Transformed(trsf)
            V.append((p.X(), p.Y(), p.Z()))
        rev = f.Orientation() == TopAbs_REVERSED
        for i in range(1, tri.NbTriangles() + 1):
            a, b, c = tri.Triangle(i).Get()
            T.append((off + a - 1, off + c - 1, off + b - 1) if rev else (off + a - 1, off + b - 1, off + c - 1))
            F.append(fi)
        off += tri.NbNodes()
    V, T, F = np.asarray(V, float), np.asarray(T, np.int64), np.asarray(F, np.int64)
    # merge coincident vertices shared by neighbouring faces (needed for a watertight mesh)
    key = np.round(V / 1e-6).astype(np.int64)
    _, first, inv = np.unique(key, axis=0, return_index=True, return_inverse=True)
    V = V[first]
    T = inv.ravel()[T]
    keep = (T[:, 0] != T[:, 1]) & (T[:, 1] != T[:, 2]) & (T[:, 0] != T[:, 2])
    return V, T[keep], F[keep]


def submesh(V, T, F, face_ids):
    sel = np.isin(F, list(face_ids))
    return V, T[sel]


def decimate(V: np.ndarray, F: np.ndarray, max_triangles: int):
    """Edge-collapse decimation (libigl decimate, else qslim) to at most max_triangles; (V, F) unchanged if small."""
    if len(F) <= max_triangles:
        return V, F
    import igl
    Vd, Fd = np.ascontiguousarray(V, np.float64), np.ascontiguousarray(F, np.int32)
    for fn in (igl.decimate, getattr(igl, "qslim", None)):
        if fn is None:
            continue
        try:
            out = fn(Vd, Fd, int(max_triangles))
        except Exception:
            continue
        arrs = [np.asarray(x) for x in out if not isinstance(x, (bool, np.bool_))]   # (ok,) U, G, J, I by version
        if len(arrs) >= 2 and arrs[0].ndim == 2 and arrs[1].ndim == 2 and 0 < len(arrs[1]) <= max_triangles:
            return arrs[0], arrs[1]
    raise RuntimeError("libigl decimation failed (non-manifold mesh?)")


def cluster_decimate(V: np.ndarray, F: np.ndarray, max_triangles: int):
    """Vertex-clustering decimation (no manifold requirement): merge vertices on a grid of cell delta, drop degenerate
    and duplicate faces; delta grows until <= max_triangles. Returns (V, F, delta)."""
    ext = float(np.max(np.ptp(V, axis=0)))
    e = np.linalg.norm(V[F[:, 1]] - V[F[:, 0]], axis=1).mean()
    delta = max(e * np.sqrt(len(F) / max_triangles), 1e-9)
    for _ in range(30):
        q = np.floor((V - V.min(0)) / delta).astype(np.int64)
        _, rep, inv = np.unique(q, axis=0, return_index=True, return_inverse=True)
        inv = inv.ravel()
        cnt = np.bincount(inv)
        Vc = np.stack([np.bincount(inv, V[:, k]) / cnt for k in range(3)], 1)
        Fc = inv[F]
        ok = (Fc[:, 0] != Fc[:, 1]) & (Fc[:, 1] != Fc[:, 2]) & (Fc[:, 0] != Fc[:, 2])
        Fc = Fc[ok]
        Fc = Fc[np.unique(np.sort(Fc, 1), axis=0, return_index=True)[1]]
        if len(Fc) <= max_triangles or delta > ext:
            return Vc, Fc, delta
        delta *= 1.1
    return Vc, Fc, delta


def _shell_on_mesh(V, F):
    """One closed TopoDS_Shell (one planar face per triangle, shared edges) of a closed manifold component."""
    from OCP.gp import gp_Pnt
    from OCP.Poly import Poly_Triangulation, Poly_Triangle
    from OCP.BRepBuilderAPI import BRepBuilderAPI_MakeShapeOnMesh
    from OCP.BRep import BRep_Builder
    from OCP.TopoDS import TopoDS_Shell
    tri = Poly_Triangulation(len(V), len(F), False)
    for i, p in enumerate(V, 1):
        tri.SetNode(i, gp_Pnt(*map(float, p)))
    for i, f in enumerate(F, 1):
        tri.SetTriangle(i, Poly_Triangle(int(f[0]) + 1, int(f[1]) + 1, int(f[2]) + 1))
    mk = BRepBuilderAPI_MakeShapeOnMesh(tri)
    mk.Build()
    b, sh = BRep_Builder(), TopoDS_Shell()
    b.MakeShell(sh)
    ex = TopExp_Explorer(mk.Shape(), TopAbs_FACE)
    while ex.More():
        b.Add(sh, ex.Current())
        ex.Next()
    sh.Closed(True)
    return sh


def _decimate_closed(V, F, max_triangles):
    """Decimate a closed multi-shell mesh, keeping it closed and manifold (libigl edge collapse, else pymeshlab
    quadric with topology preserved). Returns (V, F, method)."""
    from .export import mesh_checks, topology_ok
    if len(F) <= max_triangles:
        return V, F, "none"
    try:
        Vd, Fd = decimate(V, F, max_triangles)
        if topology_ok(mesh_checks(Vd, Fd)):
            return np.asarray(Vd, float), np.asarray(Fd, np.int64), "libigl edge collapse"
    except RuntimeError:
        pass
    import pymeshlab                                     # optional dependency (only if libigl fails)
    ms = pymeshlab.MeshSet()
    ms.add_mesh(pymeshlab.Mesh(np.asarray(V, float), np.asarray(F, np.int32)))
    ms.meshing_decimation_quadric_edge_collapse(targetfacenum=int(max_triangles), preservetopology=True,
                                                preserveboundary=True, preservenormal=True, qualitythr=0.5)
    m = ms.current_mesh()
    return m.vertex_matrix(), m.face_matrix().astype(np.int64), "pymeshlab quadric (topology preserved)"


def mesh_to_step(stl_path: str, step_path: str, max_triangles: int = 200000) -> dict:
    """Faceted STEP solid (one planar face per triangle, shared edges) of a closed multi-shell STL, decimated to
    <= max_triangles (PLAN D7).

    The STL must be watertight and manifold (dshell.export): each connected shell (outer body, sealed voids) becomes
    a closed TopoDS_Shell (BRepBuilderAPI_MakeShapeOnMesh per shell); all shells go into one solid
    (BRepBuilderAPI_MakeSolid), and ShapeFix_Solid orients them (outer boundary + inner void boundaries). The result
    is checked with BRepCheck_Analyzer and its volume compared with the mesh's. Abaqus and CAD tools can mesh it;
    for analysis-quality geometry use the STL. A mesh that is not watertight falls back to the old path (sewn
    triangles, first shell only; `closed_solid` False)."""
    import trimesh
    from OCP.STEPControl import STEPControl_Writer, STEPControl_AsIs
    from OCP.BRepBuilderAPI import BRepBuilderAPI_MakeSolid
    from OCP.ShapeFix import ShapeFix_Solid
    from .export import mesh_checks, topology_ok, _components
    m = trimesh.load(stl_path, process=True)
    n_in = len(m.faces)
    V, F = np.asarray(m.vertices, float), np.asarray(m.faces, np.int64)
    c_in = mesh_checks(V, F)
    if not topology_ok(c_in):
        return _mesh_to_step_legacy(m, step_path, max_triangles)
    V, F, dec = _decimate_closed(V, F, max_triangles)
    c = mesh_checks(V, F)
    flab = _components(F, len(V))
    mk = BRepBuilderAPI_MakeSolid()
    for i in range(int(flab.max()) + 1):
        Fi = F[flab == i]
        used = np.unique(Fi)
        remap = np.full(len(V), -1, np.int64)
        remap[used] = np.arange(len(used))
        mk.Add(_shell_on_mesh(V[used], remap[Fi]))
    fix = ShapeFix_Solid(mk.Solid())
    fix.Perform()
    shape = fix.Solid()
    vol = volume(shape)
    valid = is_valid(shape)
    w = STEPControl_Writer()
    w.Transfer(shape, STEPControl_AsIs)
    if w.Write(step_path) != IFSelect_RetDone:
        raise RuntimeError(f"STEP write failed: {step_path}")
    rel = float(vol / c["volume_mm3"] - 1.0)
    return dict(triangles_in=int(n_in), triangles_step=int(len(F)), watertight=bool(c["watertight"]),
                shells=int(c["shells"]), voids=int(c["voids"]), volume_mm3=float(c["volume_mm3"]),
                volume_in_mm3=float(c_in["volume_mm3"]), volume_step_mm3=float(vol), volume_rel_step=rel,
                decimation=dec, method="MakeShapeOnMesh per shell + MakeSolid + ShapeFix_Solid", solid=True,
                valid=bool(valid), closed_solid=bool(valid and c["watertight"] and abs(rel) < 1e-3))


def _mesh_to_step_legacy(m, step_path: str, max_triangles: int = 200000) -> dict:
    """Previous export for meshes that are not watertight: decimate, MakeShapeOnMesh (else sewing), solid of the
    first shell found (no shell when MakeShapeOnMesh returns loose faces)."""
    import trimesh
    from OCP.gp import gp_Pnt
    from OCP.Poly import Poly_Triangulation, Poly_Triangle
    from OCP.STEPControl import STEPControl_Writer, STEPControl_AsIs
    from OCP.BRepBuilderAPI import BRepBuilderAPI_MakeSolid
    from OCP.TopAbs import TopAbs_SHELL
    n_in = len(m.faces)
    dec = "none" if n_in <= max_triangles else "libigl edge collapse"
    try:
        V, F = decimate(m.vertices, m.faces, max_triangles)
    except RuntimeError:
        trimesh.repair.fill_holes(m)
        try:
            V, F = decimate(m.vertices, m.faces, max_triangles)
            dec = "libigl edge collapse (after hole filling)"
        except RuntimeError:
            V, F, delta = cluster_decimate(np.asarray(m.vertices), np.asarray(m.faces), max_triangles)
            dec = f"vertex clustering, cell {delta:.3f} mm (mesh not manifold for libigl)"
    md = trimesh.Trimesh(V, F, process=True)
    shape, method = None, None
    try:
        from OCP.BRepBuilderAPI import BRepBuilderAPI_MakeShapeOnMesh
        tri = Poly_Triangulation(len(md.vertices), len(md.faces), False)
        for i, p in enumerate(md.vertices, 1):
            tri.SetNode(i, gp_Pnt(*map(float, p)))
        for i, f in enumerate(md.faces, 1):
            tri.SetTriangle(i, Poly_Triangle(int(f[0]) + 1, int(f[1]) + 1, int(f[2]) + 1))
        mk = BRepBuilderAPI_MakeShapeOnMesh(tri)
        mk.Build()
        shape, method = mk.Shape(), "MakeShapeOnMesh"
    except Exception:
        shape = None
    if shape is None or shape.IsNull():
        from OCP.BRepBuilderAPI import BRepBuilderAPI_Sewing, BRepBuilderAPI_MakePolygon, BRepBuilderAPI_MakeFace
        sew = BRepBuilderAPI_Sewing(1e-6)
        for f in md.faces:
            poly = BRepBuilderAPI_MakePolygon(*(gp_Pnt(*map(float, md.vertices[j])) for j in f), True)
            sew.Add(BRepBuilderAPI_MakeFace(poly.Wire(), True).Face())
        sew.Perform()
        shape, method = sew.SewedShape(), "Sewing"
    solid = False
    ex = TopExp_Explorer(shape, TopAbs_SHELL)
    if ex.More():
        try:
            ms = BRepBuilderAPI_MakeSolid(TopoDS.Shell_s(ex.Current()))
            if ms.IsDone():
                shape, solid = ms.Solid(), True
        except Exception:
            pass
    w = STEPControl_Writer()
    w.Transfer(shape, STEPControl_AsIs)
    if w.Write(step_path) != IFSelect_RetDone:
        raise RuntimeError(f"STEP write failed: {step_path}")
    return dict(triangles_in=int(n_in), triangles_step=int(len(md.faces)), watertight=bool(md.is_watertight),
                volume_mm3=float(md.volume), volume_in_mm3=float(m.volume), decimation=dec, method=method, solid=solid,
                closed_solid=False)
