"""Faceted STEP from a (multi-shell) STL for re-analysis elsewhere (PLAN D7): quadric decimation to at most
`--max-faces` triangles (pymeshlab, topology and boundary preserved), then one planar face per triangle sewn into
closed shells (OCP), each shell made a solid; sealed voids are their own shells, so the solid is outer minus voids.

Usage: python stl_to_step.py final_design.stl [--out final_design.step] [--max-faces 200000] [--tol 1e-3]
Prints the volume of the STL, the decimated mesh and the STEP solid (they should agree to ~1e-3).
"""
import argparse
import os
import sys


def decimate(path, max_faces):
    import pymeshlab
    ms = pymeshlab.MeshSet()
    ms.load_new_mesh(path)
    n0 = ms.current_mesh().face_number()
    if n0 > max_faces:
        ms.meshing_decimation_quadric_edge_collapse(targetfacenum=int(max_faces), preservetopology=True,
                                                    preserveboundary=True, preservenormal=True, qualitythr=0.5)
    m = ms.current_mesh()
    return m.vertex_matrix(), m.face_matrix(), n0


def to_step(V, F, out, tol):
    from OCP.BRepBuilderAPI import (BRepBuilderAPI_MakePolygon, BRepBuilderAPI_MakeFace, BRepBuilderAPI_Sewing,
                                    BRepBuilderAPI_MakeSolid)
    from OCP.BRepGProp import BRepGProp
    from OCP.GProp import GProp_GProps
    from OCP.IFSelect import IFSelect_RetDone
    from OCP.STEPControl import STEPControl_AsIs, STEPControl_Writer
    from OCP.TopAbs import TopAbs_SHELL
    from OCP.TopExp import TopExp_Explorer
    from OCP.TopoDS import TopoDS
    from OCP.gp import gp_Pnt
    from OCP.ShapeFix import ShapeFix_Solid

    sew = BRepBuilderAPI_Sewing(tol)
    P = [gp_Pnt(*map(float, v)) for v in V]
    for a, b, c in F:
        poly = BRepBuilderAPI_MakePolygon(P[a], P[b], P[c], True)
        if poly.IsDone():
            f = BRepBuilderAPI_MakeFace(poly.Wire(), True)
            if f.IsDone():
                sew.Add(f.Face())
    sew.Perform()
    shape = sew.SewedShape()
    mk = BRepBuilderAPI_MakeSolid()
    ex = TopExp_Explorer(shape, TopAbs_SHELL)
    n_sh = 0
    while ex.More():
        mk.Add((TopoDS.Shell_s if hasattr(TopoDS, "Shell_s") else TopoDS.Shell)(ex.Current()))
        n_sh += 1
        ex.Next()
    fix = ShapeFix_Solid(mk.Solid())                     # orients shells: outer + inner (void) boundaries
    fix.Perform()
    solid = fix.Solid()
    props = GProp_GProps()
    BRepGProp.VolumeProperties_s(solid, props)
    w = STEPControl_Writer()
    w.Transfer(solid, STEPControl_AsIs)
    if w.Write(out) != IFSelect_RetDone:
        raise RuntimeError(f"STEP write failed: {out}")
    return props.Mass(), n_sh


def main(argv=None):
    ap = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    ap.add_argument("stl")
    ap.add_argument("--out")
    ap.add_argument("--max-faces", type=int, default=200_000)
    ap.add_argument("--tol", type=float, default=1e-3, help="sewing tolerance (mm)")
    a = ap.parse_args(argv)
    import numpy as np
    import trimesh
    out = a.out or os.path.splitext(a.stl)[0] + ".step"
    V, F, n0 = decimate(a.stl, a.max_faces)
    vol_stl = float(trimesh.load(a.stl, force="mesh").volume)
    vol_dec = float(trimesh.Trimesh(V, F, process=False).volume)
    vol_step, n_sh = to_step(np.asarray(V), np.asarray(F), out, a.tol)
    print(f"{a.stl}: {n0} -> {len(F)} faces, {n_sh} shells; volume STL {vol_stl:.3f}, decimated {vol_dec:.3f}, "
          f"STEP {vol_step:.3f} mm3 (rel {vol_step / vol_stl - 1:+.2e}) -> {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
