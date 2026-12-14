import sys, time, numpy as np, trimesh, igl
m = trimesh.load(sys.argv[1], process=True)
print("faces", len(m.faces), "watertight", m.is_watertight, "winding", m.is_winding_consistent)
V = np.asarray(m.vertices, np.float64); F = np.asarray(m.faces, np.int32)
for name, fn in (("decimate", lambda: igl.decimate(V, F, 200000)), ("qslim", lambda: igl.qslim(V, F, 200000))):
    t0 = time.time()
    try:
        o = fn(); print(name, [getattr(x, "shape", x) for x in o], f"{time.time()-t0:.0f} s")
    except Exception as e:
        print(name, "error", e)
