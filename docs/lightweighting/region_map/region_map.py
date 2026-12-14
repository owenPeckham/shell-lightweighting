#!/usr/bin/env python
"""Map cshell's continuous wall/closure fields onto dshell's discrete regions (mount / joint / strut).

Vertex -> region: nearest dshell segmentation cell (arrays.npz seg_xyz/seg_label) to the inward probe point
p - (r_MA/2) n  (same rule as cshell.collect.dshell_start_xi). Probes > 2 h_seg from any cell -> region 0 (unassigned).
Open vertex: not (closed | a >= r_MA) (cshell.finalise.area_fracs). Vertex area: barycentric dual (1/3 of incident tris).
Usage: python region_map.py --cshell-root RUNS --dshell-root RUNS --fallback-dshell DIR --out OUTDIR [--runs a,b] [--parts ...]
Run with the cshell env (source cshell/cluster/env.sh): needs numpy, pandas, scipy, pyvista, matplotlib."""
import argparse, json, sys
from pathlib import Path
import numpy as np, pandas as pd, pyvista as pv
from scipy.spatial import cKDTree

PARTS = {"Cantilever": "Cantilever", "L-bracket": "L-bracket", "MBB": "MBB"}
RUNS = ["default", "filt20", "filt45", "margin0", "margin005", "schedBonly", "caps2x", "taper0", "taper15",
        "taper6", "uniformwall", "uniformwall2", "Pmode_dfamoff", "dfamon"]


def load_mesh(vtp):
    m = pv.read(vtp)
    F = m.faces.reshape(-1, 4)
    assert (F[:, 0] == 3).all(), "non-triangle faces"
    T = F[:, 1:]
    V = np.asarray(m.points, float)
    n = np.cross(V[T[:, 1]] - V[T[:, 0]], V[T[:, 2]] - V[T[:, 0]])
    at = 0.5 * np.linalg.norm(n, axis=1)
    A = np.zeros(len(V)); N = np.zeros_like(V)
    for k in range(3):
        np.add.at(A, T[:, k], at / 3.0)
        np.add.at(N, T[:, k], n)          # area-weighted (unnormalised face normal = 2 area n)
    N /= np.maximum(np.linalg.norm(N, axis=1, keepdims=True), 1e-30)
    return m, V, N, A


def load_dshell(d):
    d = Path(d)
    z = np.load(d / "arrays.npz")
    xyz = z["seg_xyz"].astype(float); lab = z["seg_label"].astype(int)
    u = np.unique(np.round(xyz[:, 0], 6)); h = float(np.min(np.diff(u)))
    reg = pd.read_csv(d / "regions.csv")
    return dict(xyz=xyz, lab=lab, h=h, reg=reg, tree=cKDTree(xyz), dir=d)


def wmedian(x, w):
    if len(x) == 0: return np.nan
    o = np.argsort(x); c = np.cumsum(w[o]); return float(x[o][np.searchsorted(c, 0.5 * c[-1])])


def region_labels(V, N, r_ma, ds):
    """Inward probe; flip normals if the outward probe is closer to the cells (orientation-safe)."""
    q1 = V - 0.5 * r_ma[:, None] * N; q2 = V + 0.5 * r_ma[:, None] * N
    d1, j1 = ds["tree"].query(q1); d2, j2 = ds["tree"].query(q2)
    if np.median(d2) < np.median(d1): d1, j1 = d2, j2
    lab = ds["lab"][j1].copy(); lab[d1 > 2 * ds["h"]] = 0
    return lab, float(np.median(d1))


def process(run_dir, part, run, ds):
    f = Path(run_dir)
    m, V, N, A = load_mesh(f / "fields.vtp")
    P = m.point_data
    w = np.asarray(P["w"], float); a = np.asarray(P["a"], float); r = np.asarray(P["r_MA"], float)
    cl = (np.asarray(P["closed"]) > 0.5) | (a >= r)
    pas = np.asarray(P["passive"]) > 0.5
    open_ = ~cl
    lab, dmed = region_labels(V, N, r, ds)
    S = json.load(open(f / "summary.json"))
    act = ~pas
    chk = dict(closed_active=float(A[act & cl].sum() / A[act].sum()), hollow=float(A[act & open_].sum() / A.sum()))
    chk["d_closed"] = chk["closed_active"] - S["closed_area_frac"]; chk["d_hollow"] = chk["hollow"] - S["hollow_area_frac"]
    # region table; ids from regions.csv plus 0
    reg = ds["reg"].set_index("id"); rows = []
    for rid in [0] + list(reg.index):
        s = lab == rid
        if not s.any() and rid != 0: continue
        At = A[s].sum(); o = s & open_
        Ao = A[o].sum(); ok = o & np.isfinite(w)
        rows.append(dict(
            part=part, run=run, region=rid, type=reg.kind.get(rid, "unassigned"),
            region_vol_share=float(reg.vol_mm3.get(rid, 0) / reg.vol_mm3.sum()) if rid else 0.0,
            area_mm2=At, area_share=At / A.sum(), passive_area_frac=float(A[s & pas].sum() / At) if At else np.nan,
            hollow_frac=Ao / At if At else np.nan, open_area_mm2=Ao,
            hollow_frac_active=float(Ao / A[s & act].sum()) if A[s & act].sum() > 0 else np.nan,
            wall_mean_mm=float((A[ok] * w[ok]).sum() / A[ok].sum()) if ok.any() else np.nan,
            wall_median_mm=wmedian(w[ok], A[ok]), wall_min_mm=float(w[ok].min()) if ok.any() else np.nan,
            dshell_best_candidate=reg["best_candidate"].get(rid, ""), dshell_final=reg["final"].get(rid, "")))
    return rows, chk, dmed


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--cshell-root", required=True); ap.add_argument("--dshell-root", required=True)
    ap.add_argument("--fallback-dshell", default=None, help="dir with <Part>/arrays.npz used if dshell-root lacks it")
    ap.add_argument("--out", required=True); ap.add_argument("--runs", default=",".join(RUNS))
    ap.add_argument("--parts", default=",".join(PARTS)); ap.add_argument("--no-fig", action="store_true")
    a = ap.parse_args()
    out = Path(a.out); out.mkdir(parents=True, exist_ok=True)
    rows = []; checks = []; used = {}
    for part in a.parts.split(","):
        d = Path(a.dshell_root) / part
        if not (d / "arrays.npz").exists() and a.fallback_dshell: d = Path(a.fallback_dshell) / part
        if not (d / "arrays.npz").exists(): print("no dshell segmentation for", part); continue
        used[part] = str(d); ds = load_dshell(d)
        for run in a.runs.split(","):
            rd = Path(a.cshell_root) / run / part
            if not (rd / "summary.json").exists() or not (rd / "fields.vtp").exists(): continue
            r, chk, dmed = process(rd, part, run, ds); rows += r
            checks.append(dict(part=part, run=run, probe_median_dist_mm=dmed, unassigned_area_share=r[0]["area_share"], **chk))
            print(part, run, {k: round(v, 5) for k, v in chk.items()}, flush=True)
    df = pd.DataFrame(rows); df.to_csv(out / "cshell_by_dshell_region.csv", index=False, float_format="%.6g")
    ck = pd.DataFrame(checks); ck.to_csv(out / "check_vs_summary.csv", index=False, float_format="%.6g")
    json.dump(used, open(out / "dshell_segmentation_used.json", "w"), indent=1)
    print("max |d_closed|", ck.d_closed.abs().max(), "max |d_hollow|", ck.d_hollow.abs().max())
    if not a.no_fig: figure(df, out / "cshell_by_dshell_region.png")


def figure(df, path):
    import matplotlib; matplotlib.use("Agg")
    import matplotlib.pyplot as plt
    from matplotlib import cm, colors
    parts = list(dict.fromkeys(df.part)); order = {"mount": 0, "joint": 1, "strut": 2}
    fig, axs = plt.subplots(len(parts), 1, figsize=(13, 3.6 * len(parts)), squeeze=False)
    norm = colors.Normalize(0.5, max(2.0, np.nanmax(df.wall_mean_mm[df.run == "default"]))); cmap = cm.viridis
    for ax, part in zip(axs[:, 0], parts):
        d = df[(df.part == part) & (df.region > 0)]
        base = d[d.run == "default"].copy()
        base["o"] = base.type.map(order); base = base.sort_values(["o", "region"])
        x = np.arange(len(base)); ids = list(base.region)
        col = [cmap(norm(v)) if np.isfinite(v) else "0.85" for v in base.wall_mean_mm]
        ax.bar(x, base.hollow_frac, color=col, edgecolor="0.3", linewidth=0.5, width=0.8, zorder=2)
        oth = d[d.run != "default"]; pos = {r: i for i, r in enumerate(ids)}
        ax.scatter(oth.region.map(pos), oth.hollow_frac, s=9, marker="_", c="k", alpha=0.55, zorder=3,
                   label="other cshell runs" if part == parts[0] else None, linewidths=1.2)
        for i, s in enumerate(base.dshell_best_candidate):
            ax.text(i, 1.05, "H" if s == "hollow" else "S", ha="center", va="bottom", fontsize=7,
                    color="#c0392b" if s == "hollow" else "0.4", fontweight="bold" if s == "hollow" else None)
        n = base.type.value_counts().reindex(["mount", "joint", "strut"]).fillna(0).astype(int); c = -0.5
        for t, k in n.items():
            if k:
                ax.axvline(c, color="0.6", lw=0.8); ax.text(c + k / 2, 1.2, t, ha="center", fontsize=9); c += k
        ax.set_xticks(x); ax.set_xticklabels(ids, fontsize=7); ax.set_ylim(0, 1.3); ax.set_yticks([0, .25, .5, .75, 1])
        ax.set_xlim(-0.6, len(x) - 0.4); ax.set_ylabel("hollow area fraction"); ax.set_title(part, loc="left", fontsize=10)
        ax.grid(axis="y", color="0.9", zorder=0)
        for s in ("top", "right"): ax.spines[s].set_visible(False)
    axs[-1, 0].set_xlabel("dshell region id (grouped by type); H/S above bars: dshell best-candidate hollow/solid")
    axs[0, 0].legend(loc="upper right", frameon=False, fontsize=8)
    cb = fig.colorbar(cm.ScalarMappable(norm, cmap), ax=axs[:, 0], pad=0.01, fraction=0.02)
    cb.set_label("mean wall, default cshell [mm] (grey: no open area)")
    fig.suptitle("cshell (default) hollowing within dshell regions; bars = open area share, colour = mean wall, ticks = other cshell runs", fontsize=10, x=0.45)
    fig.savefig(path, dpi=150, bbox_inches="tight")


if __name__ == "__main__":
    main()
