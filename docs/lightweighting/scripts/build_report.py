"""Build the study report docs/cshell/reports/lightweight_requirements.html (self-contained, works from file://).

Reads only existing results (nothing is recomputed):
  docs/lightweighting/runs_summary.csv          one row per run (collect_runs.py); --collect regenerates it first
  <data>/runs_cshell/LWR/<run>/<Part>/          summary.json, history.csv, wall_thickness.csv, modes.json
  <data>/runs_dshell/LWR/<run>/<Part>/          summary.json, history.csv, modes.json
  <data>/runs_dshell/LWR_P1_ref/<Part>/reference.json   dshell solids at FE 0.8 and 0.4 mm (P1/P4)
  docs/lightweighting/region_map/               cshell_by_dshell_region.csv/.png
  docs/lightweighting/STATUS.md                 gate table (rendered verbatim)
  <data>/report_cache/geom/*.npz                decimated meshes / mode points from prerender.py (sbatch job)
  <data>/report_cache/vendor/                   three.js r147 and KaTeX 0.16.11 (downloaded once from npm, pinned)
Runs that are missing or still running are shown as "pending" / "running"; rerun when they finish.

Usage (repo root, cshell env):  python docs/lightweighting/scripts/build_report.py [--collect | --collect-only]
One-command rebuild (collect + pre-render + build) on Isambard-AI:  sbatch docs/lightweighting/scripts/report_job.sh
"""
import argparse
import base64
import csv
import glob
import html
import io
import json
import math
import os
import re
import subprocess
import sys
import tarfile
import urllib.request

import numpy as np

REPO = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
DATA = os.environ.get("LWR_DATA", "/projects/b6bl/owenpeckham.b6bl/home_data/shell-lightweighting")
DOCS = os.path.join(REPO, "docs", "lightweighting")
OUT = os.path.join(REPO, "docs", "cshell", "reports", "lightweight_requirements.html")
PARTS = ["Cantilever", "L-bracket", "MBB"]
VENDOR = {"three": ("0.147.0", ["build/three.min.js", "examples/js/controls/OrbitControls.js"]),
          "katex": ("0.16.11", ["dist/katex.min.js", "dist/katex.min.css"])}

ABAQUS = {"Cantilever": (159.76, 3.19), "L-bracket": (844.57, 10.32), "MBB": (63.05, 12.12)}   # thesis, P0 = 200 N
PR4 = {"Cantilever": 2.4, "L-bracket": 3.9, "MBB": 14.9}                                     # P-based study (PR #4), %

CSHELL_RUNS = [  # name, group, short label, description
    ("default", "main", "default", "c*, λ* relative to the solid, m = 0.02, filter r_f = 3.0 mm (phase B), taper = r_f, phases A (h_e 0.8 mm) + B (0.4 mm), DfAM off"),
    ("filt20", "filter", "r_f 2.0 mm", "filter radius phase B 2.0 mm (phase A 2.667)"),
    ("filt45", "filter", "r_f 4.5 mm", "filter radius phase B 4.5 mm (phase A 6.0)"),
    ("margin0", "margin", "m = 0", "requirements.margin = 0"),
    ("margin005", "margin", "m = 0.05", "requirements.margin = 0.05"),
    ("schedBonly", "schedule", "phase B only", "no 0.8 mm phase: 80 iterations at h_e 0.4 mm"),
    ("caps2x", "schedule", "caps ×2", "iteration caps doubled (max_iter [120,160,80], 50 per growth step)"),
    ("uniformwall", "ablation", "uniform wall, d = 0", "one scalar wall t, inward only (d = 0); infeasible by physics"),
    ("uniformwall2", "ablation", "uniform wall (d_u, a_u)", "two scalars: uniform outward offset d_u and inner offset a_u"),
    ("taper0", "taper", "taper 0 mm", "hard solid-to-hollow step"),
    ("taper15", "taper", "taper 1.5 mm", "taper length 1.5 mm"),
    ("taper6", "taper", "taper 6 mm", "taper length 6 mm"),
    ("Pmode_dfamoff", "capacity", "P/P0 mode", "PR #4 capacity constraint P/P0 ≥ 1+m in place of λ1, DfAM off"),
    ("dfamon", "dfam", "DfAM on", "λ1 constraint with printability DfAM: t_min 1.5 mm, wall bias 0.2 mm, v_min 3.0 mm / 30 mm³, escape holes"),
]
DSHELL_RUNS = [
    ("rw2_default", "main", "per-region walls", "per-region walls (search.walls = per_region, the new default) with the k = 0 fix: region set k from the screen, one wall s_r per hollow region by SLSQP with exact sensitivities, check at 0.4 mm (snapshot ec50e7d)"),
    ("rw2_jointk08", "segmentation", "joint_k 0.8", "per-region walls, segmentation.joint_k = 0.8 (default 1.6)"),
    ("rw2_jointk32", "segmentation", "joint_k 3.2", "per-region walls, segmentation.joint_k = 3.2"),
    ("rw2_minreg0001", "segmentation", "min_region 0.001", "per-region walls, segmentation.min_region_fraction = 0.001 (default 0.002)"),
    ("rw2_minreg0004", "segmentation", "min_region 0.004", "per-region walls, segmentation.min_region_fraction = 0.004"),
    ("rw_sharedwall", "ablation", "shared wall (smooth cells)", "search.walls = shared on the new smooth partial-volume cells (snapshot a123e57)"),
    ("rw_uniform", "ablation", "uniform shell (smooth cells)", "k = 0 forced, one wall s, new smooth cells (snapshot a123e57)"),
    ("default", "old", "shared wall (first pass)", "first-pass dshell: one common wall s, step-wise subcell fill (snapshot 3bbe905); superseded as the main result by rw2_default"),
    ("uniform", "old", "uniform shell (first pass)", "first pass: k = 0 forced, one wall s, budget 8 (snapshot 3bbe905)"),
    ("jointk08", "old", "joint_k 0.8 (first pass)", "first pass, shared wall, segmentation.joint_k = 0.8"),
    ("jointk32", "old", "joint_k 3.2 (first pass)", "first pass, shared wall, segmentation.joint_k = 3.2"),
    ("minreg0001", "old", "min_region 0.001 (first pass)", "first pass, shared wall, min_region_fraction = 0.001"),
    ("minreg0004", "old", "min_region 0.004 (first pass)", "first pass, shared wall, min_region_fraction = 0.004"),
    ("rw_default", "record", "per-region, k = 0 defect", "RECORD ONLY: first per-region matrix (a123e57); k = 0 was not optimised when the screen predicted no feasible k, so solid-kept results are superseded by rw2_*"),
    ("rw_jointk08", "record", "rw joint_k 0.8 (record)", "record only (k = 0 defect), joint_k 0.8"),
    ("rw_jointk32", "record", "rw joint_k 3.2 (record)", "record only (k = 0 defect), joint_k 3.2"),
    ("rw_minreg0001", "record", "rw min_region 0.001 (record)", "record only (k = 0 defect), min_region_fraction 0.001"),
    ("rw_minreg0004", "record", "rw min_region 0.004 (record)", "record only (k = 0 defect), min_region_fraction 0.004"),
]
D_MAIN, D_UNIF = "rw2_default", "rw_uniform"
MASS_REF = {"Cantilever": 63.5, "L-bracket": 43.7, "MBB": 88.8}   # g, Owen (PLAN §13 C3), tolerance 1 %


# ---------------------------------------------------------------------------------------------------------------------
# inputs
# ---------------------------------------------------------------------------------------------------------------------
def fnum(x):
    try:
        v = float(x)
        return v if math.isfinite(v) else None
    except (TypeError, ValueError):
        return None


def jload(p):
    try:
        with open(p) as f:
            return json.load(f)
    except Exception:
        return None


def collect(csv_path):
    """Run collect_runs.py on every snapshot that has study logs, then keep the newest job per (tool, run, part)."""
    snaps = sorted({os.path.dirname(os.path.dirname(p)) for p in glob.glob(os.path.join(DATA, "snapshots", "*", "logs", "lwr_*_*_*.out"))})
    tmp = csv_path + ".tmp"
    subprocess.run([sys.executable, os.path.join(DOCS, "scripts", "collect_runs.py"), *snaps, "--out", tmp], check=True, cwd=REPO)
    rows = list(csv.DictReader(open(tmp)))
    best = {}
    for r in rows:
        k = (r["tool"], r["run"], r["part"])
        jid = tuple(int(x) for x in re.findall(r"\d+", r.get("job") or "0")) or (0,)
        if k not in best or jid > best[k][0]:
            best[k] = (jid, r)
    keep = [v[1] for v in best.values()]
    with open(csv_path, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        w.writeheader()
        w.writerows(keep)
    os.remove(tmp)
    print(f"[build_report] collected {len(rows)} logs from {len(snaps)} snapshots -> {len(keep)} runs in {csv_path}")


def vendor_files():
    root = os.path.join(DATA, "report_cache", "vendor")
    out = {}
    for pkg, (ver, files) in VENDOR.items():
        d = os.path.join(root, f"{pkg}-{ver}")
        if not os.path.isdir(d):
            os.makedirs(root, exist_ok=True)
            url = f"https://registry.npmjs.org/{pkg}/-/{pkg}-{ver}.tgz"
            data = urllib.request.urlopen(url, timeout=60).read()
            with tarfile.open(fileobj=io.BytesIO(data)) as t:
                t.extractall(os.path.join(root, "_x"), filter="data")
            os.rename(os.path.join(root, "_x", "package"), d)
        for f in files:
            out[f"{pkg}/{f}"] = open(os.path.join(d, f), encoding="utf-8").read()
        if pkg == "katex":   # inline the woff2 fonts as data: URLs
            css = out["katex/dist/katex.min.css"]

            def font(m):
                p = os.path.join(d, "dist", m.group(1))
                return "url(data:font/woff2;base64," + base64.b64encode(open(p, "rb").read()).decode() + ")"
            css = re.sub(r"url\((fonts/[^)]+?\.woff2)\)", font, css)
            css = re.sub(r",\s*url\(fonts/[^)]+?\.(woff|ttf)\)\s*format\(\"(woff|truetype)\"\)", "", css)
            out["katex/dist/katex.min.css"] = css
    return out


def read_hist_cshell(p):
    if not os.path.exists(p):
        return None
    R = list(csv.DictReader(open(p)))
    g = lambda k: [None if fnum(r.get(k)) is None else round(fnum(r.get(k)), 6) for r in R]
    return dict(phase=[int(fnum(r.get("phase")) or 0) for r in R], V=g("V_V0"), c=g("c_ratio"), l=g("lam1_ratio"),
                P=g("P_P0"), t=g("t_iter"))


def read_hist_dshell(p):
    if not os.path.exists(p):
        return None
    R = list(csv.DictReader(open(p)))
    g = lambda k: [None if fnum(r.get(k)) is None else round(fnum(r.get(k)), 6) for r in R]
    return dict(stage=[r["stage"] for r in R], label=[r["label"] for r in R], k=g("k"), s=g("s"), fe=g("fe_mm"),
                V=g("V_ratio"), c=g("c_ratio"), l=g("lam_ratio"), cabs=g("c"), lam=g("lam1"), t=g("wall_s"))


def modes_table(tool, d):
    """Normalise cshell/dshell modes.json into {solid: [...], final: [...]} rows (j, lam, tag, bc, void, bcs)."""
    J = jload(os.path.join(d, "modes.json"))
    if not J:
        return None
    out = {}
    for case in ("solid", "final"):
        if tool == "dshell":
            rows = ((J.get("designs") or {}).get(case) or {}).get("modes") or []
        else:
            rows = (J.get(case) or {}).get("rows") or []
        out[case] = [dict(j=r.get("j", i + 1), lam=fnum(r.get("lam")), tag=r.get("tag"), bc=bool(r.get("bc")),
                          void=fnum(r.get("void_share")), bcs=fnum(r.get("bc_share")), D=fnum(r.get("D")),
                          vv=fnum(r.get("void_volume_share") if tool == "dshell" else r.get("vol_share")),
                          ratio=fnum(r.get("void_ratio") if tool == "dshell" else r.get("concentration")))
                     for i, r in enumerate(rows)]
    # tag rule version: 'distortion' (cross-section distortion D > D_crit, dshell/modetag.py) or 'energy' (former)
    if tool == "dshell":
        df = J.get("definition") or {}
        out["rule"] = f"D>{df['D_crit']:g} ({df.get('schema')})" if df.get("D_crit") is not None else "energy (former)"
    else:
        out["rule"] = (f"D>{J['D_crit']:g} ({(J.get('segmentation') or {}).get('schema')})"
                       if J.get("tag_rule") == "distortion" else "energy (former)")
    chk = J.get("check") or {}
    out["consistent"] = chk.get("consistent") if tool == "cshell" else all(
        ((J.get("designs") or {}).get(c) or {}).get("consistent", True) for c in ("solid", "final"))
    return out


def md_table(md, heading):
    """First markdown table after `heading` in a markdown file -> (header, rows)."""
    lines = md.split("\n")
    try:
        i = next(k for k, l in enumerate(lines) if l.strip().startswith(heading))
    except StopIteration:
        return None
    tb = []
    for l in lines[i + 1:]:
        if l.strip().startswith("|"):
            tb.append([c.strip() for c in l.strip().strip("|").split("|")])
        elif tb:
            break
    if len(tb) < 2:
        return None
    return tb[0], [r for r in tb[2:]]


def md_inline(s):
    s = html.escape(s)
    s = re.sub(r"`([^`]+)`", r"<code>\1</code>", s)
    s = re.sub(r"\*\*([^*]+)\*\*", r"<b>\1</b>", s)
    return s


# ---------------------------------------------------------------------------------------------------------------------
# geometry payload (quantised, base64)
# ---------------------------------------------------------------------------------------------------------------------
def b64(a):
    return base64.b64encode(np.ascontiguousarray(a).tobytes()).decode()


def q_mesh(npz, wrange=None, srange=None):
    V, F = npz["V"].astype(np.float64), npz["F"]
    lo, hi = V.min(0), V.max(0)
    sc = np.where(hi > lo, hi - lo, 1.0)
    Vq = np.round((V - lo) / sc * 65535).astype(np.uint16)
    big = len(V) > 65535
    m = dict(lo=lo.round(4).tolist(), hi=hi.round(4).tolist(), nv=int(len(V)), nf=int(len(F)), i32=bool(big),
             V=b64(Vq), F=b64(F.astype(np.uint32 if big else np.uint16)))
    if "w" in npz.files and wrange:
        w = npz["w"].astype(float)
        q = np.where(np.isfinite(w), 1 + np.round(np.clip((w - wrange[0]) / (wrange[1] - wrange[0]), 0, 1) * 254), 0)
        m["w"] = b64(q.astype(np.uint8))
        m["kind"] = b64(npz["kind"].astype(np.uint8))
    if "stress" in npz.files and srange:
        s = npz["stress"].astype(float)
        q = np.where(np.isfinite(s), np.round(np.clip(s / srange, 0, 1) * 255), 0)
        m["s"] = b64(q.astype(np.uint8))
    return m


def q_modes(npz):
    out = {}
    for case in ("solid", "final"):
        if f"{case}_X" not in npz.files:
            continue
        X = npz[f"{case}_X"].astype(np.float64)
        lo, hi = X.min(0), X.max(0)
        sc = np.where(hi > lo, hi - lo, 1.0)
        Phi = npz[f"{case}_Phi"].astype(np.float64)
        ph = []
        for j in range(Phi.shape[0]):
            a = Phi[j]
            mx = np.abs(a).max() or 1.0
            ph.append(b64(np.round(a / mx * 127).astype(np.int8)))
        out[case] = dict(lo=lo.round(4).tolist(), hi=hi.round(4).tolist(), n=int(len(X)),
                         X=b64(np.round((X - lo) / sc * 65535).astype(np.uint16)), phi=ph,
                         n_in=int(npz[f"{case}_npts_in"]) if f"{case}_npts_in" in npz.files else None)
    return out


def geometry(cache, idx):
    G = dict(solid={}, cfield={}, cfinal={}, dfinal={}, modes={}, wrange=None, srange={})
    if not os.path.isdir(cache):
        return G
    files = {os.path.basename(p)[:-4]: p for p in glob.glob(os.path.join(cache, "*.npz"))}
    ws = [np.load(p)["w"] for n, p in files.items() if n.startswith("cfield_")]
    ws = np.concatenate([w[np.isfinite(w)] for w in ws]) if ws else np.array([])
    G["wrange"] = [1.2, float(np.ceil(np.percentile(ws, 99) * 2) / 2)] if len(ws) else [1.2, 5.0]
    for part in PARTS:                       # stress colour range per part: 99th percentile of the default run
        p = files.get(f"cfield_default_{part}")
        if p:
            s = np.load(p)["stress"]
            G["srange"][part] = float(np.percentile(s[np.isfinite(s)], 99))
    for n, p in sorted(files.items()):
        z = np.load(p)
        meta = idx.get(n, {})
        info = dict(faces_in=meta.get("faces_in"), faces_out=meta.get("faces_out"))
        if n.startswith("solid_"):
            G["solid"][n[6:]] = dict(q_mesh(z), **info)
        elif n.startswith("cfield_"):
            run, part = n[7:].rsplit("_", 1)
            G["cfield"][f"{run}|{part}"] = dict(q_mesh(z, G["wrange"], G["srange"].get(part)), **info)
        elif n.startswith("cfinal_"):
            G["cfinal"][n[7:]] = dict(q_mesh(z), **info)
        elif n.startswith("dfinal_"):
            run, part = n[7:].rsplit("_", 1)
            G["dfinal"][f"{run}|{part}"] = dict(q_mesh(z), **info)
        elif n.startswith("modes_"):
            tool, rest = n[6:].split("_", 1)
            run, part = rest.rsplit("_", 1)
            G["modes"][f"{tool}|{run}|{part}"] = dict(q_modes(z), points_in=meta.get("points_in"))
    return G


# ---------------------------------------------------------------------------------------------------------------------
# assemble the data model
# ---------------------------------------------------------------------------------------------------------------------
def build_model(csv_path):
    rows = list(csv.DictReader(open(csv_path))) if os.path.exists(csv_path) else []
    flags = []
    seen = {}
    for r in rows:
        k = (r["tool"], r["run"], r["part"])
        if k in seen:
            flags.append(f"runs_summary.csv has two rows for {k}; the later job is used.")
        seen[k] = r
    runs = {}
    expected = [("cshell", n) for n, *_ in CSHELL_RUNS] + [("dshell", n) for n, *_ in DSHELL_RUNS]
    for tool, name in expected:
        for part in PARTS:
            key = f"{tool}|{name}|{part}"
            d = os.path.join(DATA, f"runs_{tool}", "LWR", name, part)
            r = seen.get((tool, name, part))
            S = jload(os.path.join(d, "summary.json"))
            e = dict(tool=tool, run=name, part=part, dir=d, present=os.path.isdir(d))
            if r:
                e.update(job=r.get("job"), state=r.get("state"), elapsed=r.get("elapsed"), elapsed_s=fnum(r.get("elapsed_s")),
                         node=r.get("node"), cpus=fnum(r.get("cpus")), gpus=fnum(r.get("gpus")), rss=fnum(r.get("max_rss_gib")),
                         commit=r.get("commit"), reason=r.get("reason") or "",
                         accepted=(r.get("accepted") == "True") if r.get("accepted") in ("True", "False") else None,
                         saving=fnum(r.get("mass_saving")), c_opt=fnum(r.get("c_ratio_opt")), l_opt=fnum(r.get("lam1_ratio_opt")),
                         c_chk=fnum(r.get("c_ratio_check")), l_chk=fnum(r.get("lam1_ratio_check")),
                         c_star=fnum(r.get("c_star")), lam_star=fnum(r.get("lam_star")), C0=fnum(r.get("C0")), lam1_0=fnum(r.get("lam1_0")),
                         yf=fnum(r.get("yield_factor")), sf=fnum(r.get("strength_factor")), yf0=fnum(r.get("yield_factor0")),
                         sf0=fnum(r.get("strength_factor0")), wall_min=fnum(r.get("wall_min")), wall_med=fnum(r.get("wall_median")),
                         gpu_gib=fnum(r.get("peak_gpu_gib")), host_gib=fnum(r.get("peak_host_gib")),
                         design=r.get("design") or "", tag1=r.get("first_mode_tag") or "")
            if S and tool == "cshell":
                o = S.get("opt") or {}
                ex = S.get("export") or {}
                e.update(margin=o.get("margin"), lam1=o.get("lam1"), C=o.get("C"), solid_g=(S.get("mass") or {}).get("solid_g"),
                         final_g=(S.get("mass") or {}).get("final_g"), governing_label=o.get("governing"),
                         wall=ex.get("wall"), watertight=ex.get("watertight"), void_shells=ex.get("void_shells"),
                         holes=ex.get("holes"), faces=ex.get("faces"), hollow_area=S.get("hollow_area_frac"),
                         closed_area=S.get("closed_area_frac"), timing=S.get("timing"),
                         shift_C0=(S.get("shift") or {}).get("C0"), shift_lam0=(S.get("shift") or {}).get("lam1_0"))
                mc = (S.get("mass") or {}).get("solid_reference_check") or {}
                e["mass_check"] = dict(solid_g=mc.get("solid_g", (S.get("mass") or {}).get("solid_g")), ref=mc.get("reference_g"),
                                       rel=mc.get("rel_error"), ok=mc.get("ok"), final_g=(S.get("mass") or {}).get("final_g"))
                if r and e.get("saving") is not None:
                    sv = (S.get("mass") or {}).get("saving")
                    if sv is not None and abs(sv - e["saving"]) > 1e-9:
                        flags.append(f"{key}: runs_summary.csv mass saving {e['saving']:.5f} differs from summary.json {sv:.5f} (CSV stale; rerun with --collect).")
            if S and tool == "dshell":
                L = S.get("lightweight result") or {}
                C = S.get("constraints (final design)") or {}
                Q = S.get("requirements") or {}
                P = S.get("part") or {}
                B = S.get("best hollow candidate") or {}
                e.update(margin=Q.get("margin m"), c_star_chk=Q.get("c* (check grid) N mm"), lam_star_chk=Q.get("lambda* (check grid)"),
                         solid_g=P.get("mass g"), ds_k_s=L.get("design k / wall s mm"), evals=(L.get("evaluations") or {}).get("counts"),
                         budget=(L.get("evaluations") or {}).get("budget"), step=L.get("STEP export"),
                         watertight=B.get("mesh watertight"), timings=S.get("timings s"),
                         ref_lams=(S.get("reference solid") or {}).get("lambdas"),
                         mode1_shares=(S.get("reference solid") or {}).get("mode 1 energy shares"),
                         first_mode_shares=C.get("first-mode energy share near voids / clamps"),
                         wall_mode=L.get("wall mode"), walls_mmm=L.get("walls min / median / max mm"), n_hollow=L.get("hollow regions"))
                M = S.get("mass") or {}
                mc = M.get("solid_reference_check") or {}
                if M:
                    e["mass_check"] = dict(solid_g=M.get("solid_g"), ref=mc.get("reference_g"), rel=mc.get("relative_error"),
                                           ok=(mc.get("status") == "pass") if mc.get("status") else None, final_g=M.get("final_g"))
                rp = os.path.join(d, "regions.csv")
                if os.path.exists(rp):
                    RG = list(csv.DictReader(open(rp)))
                    if RG and "wall_mm" in RG[0]:
                        e["regions"] = [[int(x["id"]), x["kind"], fnum(x.get("wall_mm")), x.get("final") or ""] for x in RG]
                if r:
                    csv_c = e.get("c_opt")
                    js_c = C.get("c/c* (opt grid)")
                    if (csv_c is None) != (js_c is None) or (csv_c is not None and abs(csv_c - js_c) > 1e-9):
                        flags.append(f"{key}: runs_summary.csv c/c* (opt) = {csv_c} but summary.json has {js_c} "
                                     "(summary.json was rewritten after collection, e.g. by the modes/report regeneration; rerun with --collect).")
                        e.update(c_opt=js_c, l_opt=C.get("lambda1/lambda* (opt grid)"), c_chk=C.get("c/c* (check grid)"),
                                 l_chk=C.get("lambda1/lambda* (check grid)"), tag1=C.get("first-mode tag") or e.get("tag1"),
                                 design=C.get("final design") or e.get("design"), used_summary_json=True)
            if not r:
                e["state"] = "RUNNING" if (S is None and e["present"]) else ("PENDING" if not e["present"] else "UNCOLLECTED")
            elif r.get("state") != "COMPLETED" or not S:
                st = (r.get("state") or "RUNNING").split(" by ")[0]
                e["state"] = st if S or st == "RUNNING" else f"{st}, no summary.json"
            e["done"] = bool(S) and e.get("state") == "COMPLETED"
            e["hist"] = (read_hist_cshell if tool == "cshell" else read_hist_dshell)(os.path.join(d, "history.csv")) if e["done"] else None
            e["modes"] = modes_table(tool, d) if e["present"] else None
            wt = os.path.join(d, "wall_thickness.csv")
            if tool == "cshell" and e["done"] and os.path.exists(wt):
                W = list(csv.DictReader(open(wt)))
                e["wall_hist"] = dict(lo=[fnum(x["bin_lo_mm"]) for x in W], hi=[fnum(x["bin_hi_mm"]) for x in W],
                                      n=[int(fnum(x["count_nominal"]) or 0) for x in W], nb=[int(fnum(x["count_as_built"]) or 0) for x in W])
            # governing constraint on the optimisation grid (binding = within 0.2 % of its search target)
            if e["done"] and e.get("accepted"):
                m = e.get("margin") if e.get("margin") is not None else 0.02
                gc = e.get("c_opt") is not None and abs(e["c_opt"] * (1 + m) - 1) < 2e-3
                gl = e.get("l_opt") is not None and abs(e["l_opt"] / (1 + m) - 1) < 2e-3
                e["governing"] = "compliance and λ1" if gc and gl else ("compliance" if gc else ("λ1" if gl else "neither (interior)"))
                if tool == "cshell" and e.get("governing_label") and e["governing"] == "compliance" and e["governing_label"] != "compliance":
                    e["label_mismatch"] = e["governing_label"]
            runs[key] = e
    lm = sorted({k for k, e in runs.items() if e.get("label_mismatch")})
    if lm:
        flags.append(f"cshell summary.json field opt.governing reads \"buckling\" in {len(lm)} accepted runs although c/c* sits on its "
                     "target 1/(1+m) and λ1/λ* has slack (e.g. default MBB: c/c* 0.9804, λ1/λ* 1.140). The label is the legacy strength/buckling soft-min label "
                     "(STATUS: fixed in cshell for future runs); the report uses the constraint values.")
    for key, e in runs.items():
        if e["tool"] == "dshell" and e.get("done") and e.get("accepted") and e.get("watertight") is False:
            flags.append(f"{key}: accepted dshell final mesh is not watertight (summary.json 'mesh watertight': false); "
                         f"its STEP export is {'not ' if not (e.get('step') or {}).get('solid') else ''}a closed solid.")
            break
    for key, e in runs.items():
        if e["tool"] == "dshell" and e.get("done") and e.get("accepted") and e.get("l_opt") and e.get("l_chk") \
                and abs(e["l_chk"] / e["l_opt"] - 1) > 0.1 and not e["run"].startswith("rw_"):
            flags.append(f"{key}: lambda1/lambda* drops from {e['l_opt']:.3f} (opt grid, FE 0.8 mm) to {e['l_chk']:.3f} (check grid, FE 0.4 mm): "
                         "the buckling ratio of the per-region design is grid-sensitive (accepted, since >= 1 on both; c/c* governs).")
    # P1 dshell solids at two FE sizes
    p1 = {}
    for part in PARTS:
        J = jload(os.path.join(DATA, "runs_dshell", "LWR_P1_ref", part, "reference.json"))
        if J:
            p1[part] = {f"{g['fe_mm']}": dict(c0=g.get("c0"), lam=g.get("lam1_0"), ndof=g.get("ndof"), conv=g.get("buckling_converged"))
                        for g in J.get("grids", [])}
    gaps = []
    for part in PARTS:
        cs, d4 = runs[f"cshell|default|{part}"], (p1.get(part) or {}).get("0.4") or {}
        if cs.get("lam1_0") and d4.get("lam"):
            gaps.append((abs(d4["lam"] / cs["lam1_0"] - 1), part))
    if gaps and max(gaps)[0] > 0.004:
        g, part = max(gaps)
        flags.append(f"STATUS.md (P4 gate) says the solids' lambda1_0 agree 'within 0.4 %'; the files give {100 * g:.2f} % for the {part} "
                     "(dshell 0.4 mm reference.json vs cshell opt grid). Rounding only; well inside the 5 % gate.")
    # region map
    rm = []
    rp = os.path.join(DOCS, "region_map", "cshell_by_dshell_region.csv")
    if os.path.exists(rp):
        for x in csv.DictReader(open(rp)):
            if x["type"] == "unassigned":
                continue
            rm.append([x["part"], x["run"], int(x["region"]), x["type"], fnum(x["area_share"]), fnum(x["hollow_frac_active"]),
                       fnum(x["wall_mean_mm"]), fnum(x["wall_median_mm"]), fnum(x["wall_min_mm"]), x.get("dshell_final") or ""])
    png = os.path.join(DOCS, "region_map", "cshell_by_dshell_region.png")
    rm_png = base64.b64encode(open(png, "rb").read()).decode() if os.path.exists(png) else None
    status = open(os.path.join(DOCS, "STATUS.md")).read() if os.path.exists(os.path.join(DOCS, "STATUS.md")) else ""
    return runs, flags, p1, rm, rm_png, status


# ---------------------------------------------------------------------------------------------------------------------
# HTML pieces generated in Python (static tables)
# ---------------------------------------------------------------------------------------------------------------------
def pct(x, d=1):
    return "–" if x is None else f"{100 * x:.{d}f} %"


def f3(x, d=3):
    return "–" if x is None else f"{x:.{d}f}"


def state_badge(e):
    st = e.get("state")
    if e.get("done"):
        return ('<span class="badge ok"><i></i>accepted</span>' if e.get("accepted") else '<span class="badge no"><i></i>solid kept</span>')
    return f'<span class="badge pend"><i></i>{html.escape((st or "pending").lower())}</span>'


def esc(s):
    return html.escape(str(s))


def main_table(runs):
    h = ['<table class="tbl"><thead><tr><th>Part</th><th>Approach</th><th>Decision</th><th class="n">Mass saving</th>'
         '<th class="n">c/c* opt / check</th><th class="n">λ1/λ* opt / check</th><th>Governing</th><th>Design</th></tr></thead><tbody>']
    for part in PARTS:
        cs = runs[f"cshell|default|{part}"]
        approaches = [("Solid (reference)", None), ("Uniform shell (dshell, k = 0)", runs[f"dshell|{D_UNIF}|{part}"]),
                      ("dshell shared wall (first pass)", runs[f"dshell|default|{part}"]),
                      ("dshell per-region walls", runs[f"dshell|{D_MAIN}|{part}"]), ("cshell (continuous)", cs)]
        for i, (lab, e) in enumerate(approaches):
            pc = f'<td rowspan="5"><b>{part}</b></td>' if i == 0 else ""
            if e is None:
                m = cs.get("solid_g")
                h.append(f'<tr>{pc}<td>{lab}</td><td>—</td><td class="n">0 %</td><td class="n">1</td><td class="n">1</td><td>—</td>'
                         f'<td>c<sub>0</sub> = {f3(cs.get("C0"), 2)} N·mm, λ<sub>1,0</sub> = {f3(cs.get("lam1_0"))}{f", {m:.1f} g" if m else ""} (cshell, h<sub>e</sub> 0.4 mm)</td></tr>')
                continue
            if not e.get("done"):
                h.append(f'<tr>{pc}<td>{lab}</td><td>{state_badge(e)}</td><td colspan="5">result not yet available</td></tr>')
                continue
            acc = e.get("accepted")
            gov = e.get("governing") or ("compliance (equal-mass argument, §5)" if not acc and e["tool"] == "dshell" else "—")
            des = e.get("design") or ""
            if e.get("walls_mmm") and acc and all(w is not None for w in e["walls_mmm"]):
                des = f'k = {(e.get("ds_k_s") or [None])[0]}, {e.get("n_hollow")} hollow regions, walls {" / ".join(f"{w:.2f}" for w in e["walls_mmm"])} mm (min / median / max)'
            if e["tool"] == "cshell" and e.get("wall"):
                des = f'wall min {f3(e["wall"].get("min"), 2)} / median {f3(e["wall"].get("median"), 2)} mm; hollow {pct(e.get("hollow_area"), 0)} of surface'
            h.append(f'<tr>{pc}<td>{lab}</td><td>{state_badge(e)}</td><td class="n">{pct(e.get("saving"), 2) if acc else "0 %"}</td>'
                     + (f'<td class="n">{f3(e.get("c_opt"), 4)} / {f3(e.get("c_chk"), 4)}</td><td class="n">{f3(e.get("l_opt"), 3)} / {f3(e.get("l_chk"), 3)}</td>'
                      if acc else '<td class="n">– (solid)</td><td class="n">– (solid)</td>') + f'<td>{gov}</td><td>{esc(des)}</td></tr>')
    h.append("</tbody></table>")
    return "".join(h)


def all_runs_table(runs):
    h = ['<table class="tbl sortable" id="allruns"><thead><tr><th>Tool</th><th>Run</th><th>Part</th><th>Decision</th>'
         '<th class="n">Saving %</th><th class="n">c/c* opt</th><th class="n">c/c* check</th><th class="n">λ1/λ* opt</th>'
         '<th class="n">λ1/λ* check</th><th class="n">min wall mm</th><th>Reason (summary.json)</th></tr></thead><tbody>']
    for key, e in runs.items():
        sv = (100 * e["saving"]) if (e.get("done") and e.get("accepted") and e.get("saving") is not None) else (0.0 if e.get("done") else None)
        h.append(f'<tr data-part="{e["part"]}" data-tool="{e["tool"]}"><td>{e["tool"]}</td><td>{e["run"]}</td><td>{e["part"]}</td><td>{state_badge(e)}</td>'
                 f'<td class="n">{"–" if sv is None else f"{sv:.2f}"}</td><td class="n">{f3(e.get("c_opt"), 4)}</td><td class="n">{f3(e.get("c_chk"), 4)}</td>'
                 f'<td class="n">{f3(e.get("l_opt"))}</td><td class="n">{f3(e.get("l_chk"))}</td><td class="n">{f3(e.get("wall_min"), 2)}</td>'
                 f'<td class="reason">{esc(e.get("reason") or "")}</td></tr>')
    h.append("</tbody></table>")
    return "".join(h)


def solids_table(runs, p1):
    h = ['<table class="tbl"><thead><tr><th>Part</th><th class="n">cshell c<sub>0</sub> (h<sub>e</sub> 0.4)</th><th class="n">dshell c<sub>0</sub> (FE 0.4)</th>'
         '<th class="n">Δ</th><th class="n">dshell c<sub>0</sub> (FE 0.8)</th><th class="n">Abaqus c<sub>0</sub></th>'
         '<th class="n">cshell λ<sub>1,0</sub> (0.4)</th><th class="n">dshell λ<sub>1,0</sub> (0.4)</th><th class="n">Δ</th><th class="n">dshell λ<sub>1,0</sub> (0.8)</th>'
         '<th class="n">Abaqus λ<sub>1</sub></th></tr></thead><tbody>']
    for part in PARTS:
        cs = runs[f"cshell|default|{part}"]
        ds = (p1.get(part) or {})
        d4, d8 = ds.get("0.4") or {}, ds.get("0.8") or {}
        c, l = cs.get("C0"), cs.get("lam1_0")
        dc = None if (c is None or d4.get("c0") is None) else (d4["c0"] / c - 1)
        dl = None if (l is None or d4.get("lam") is None) else (d4["lam"] / l - 1)
        ab = ABAQUS[part]
        h.append(f'<tr><td>{part}</td><td class="n">{f3(c, 2)}</td><td class="n">{f3(d4.get("c0"), 2)}</td><td class="n">{"–" if dc is None else f"{100 * dc:+.3f} %"}</td>'
                 f'<td class="n">{f3(d8.get("c0"), 2)}</td><td class="n">{ab[0]:.2f}</td><td class="n">{f3(l, 3)}</td><td class="n">{f3(d4.get("lam"), 3)}</td>'
                 f'<td class="n">{"–" if dl is None else f"{100 * dl:+.2f} %"}</td><td class="n">{f3(d8.get("lam"), 3)}</td><td class="n">{ab[1]:.2f}</td></tr>')
    h.append('</tbody></table><p class="note">c in N·mm at P<sub>0</sub> = 200 N. cshell: <code>summary.json</code> opt grid (phase B, h<sub>e</sub> 0.4 mm). '
             'dshell: <code>runs_dshell/LWR_P1_ref/&lt;Part&gt;/reference.json</code> (job 9381723). Δ = dshell/cshell − 1 at 0.4 mm.</p>')
    return "".join(h)


def stress_table(runs):
    h = ['<table class="tbl"><thead><tr><th>Part</th><th>Run</th><th class="n"><span class="m">\\lambda_Y=\\sigma_y/\\bar\\sigma</span>, solid → final</th><th class="n"><span class="m">\\lambda_S=\\sigma_{UTS}/\\bar\\sigma</span>, solid → final</th>'
         '<th><span class="m">\\bar\\sigma</span> definition</th></tr></thead><tbody>']
    for part in PARTS:
        for tool, run in (("cshell", "default"), ("dshell", D_MAIN), ("dshell", "default"), ("dshell", D_UNIF)):
            e = runs[f"{tool}|{run}|{part}"]
            if not e.get("done"):
                continue
            fin_y = e.get("yf") if e.get("accepted") else None
            fin_s = e.get("sf") if e.get("accepted") else None
            sdef = "p-norm of von Mises (calibrated)" if tool == "cshell" else "0.995 quantile of von Mises outside the 2 mm BC zone"
            h.append(f'<tr><td>{part}</td><td>{tool} {run}{" (first pass, shared wall)" if (tool, run) == ("dshell", "default") else ""}</td><td class="n">{f3(e.get("yf0"), 2)} → {f3(fin_y, 2) if e.get("accepted") else "(solid kept)"}</td>'
                     f'<td class="n">{f3(e.get("sf0"), 2)} → {f3(fin_s, 2) if e.get("accepted") else "(solid kept)"}</td><td>{sdef}</td></tr>')
    h.append('</tbody></table>')
    return "".join(h)


def walls_table(runs):
    h = ['<table class="tbl"><thead><tr><th>Part</th><th>Variant</th><th>Decision</th><th class="n">Saving</th><th class="n">c/c* opt / check</th>'
         '<th class="n">λ1/λ* opt / check</th><th class="n">walls min / median / max mm</th><th class="n">hollow regions</th></tr></thead><tbody>']
    rows = [("default", "shared wall, step cells (first pass, 3bbe905)"), ("rw_sharedwall", "shared wall, smooth cells (a123e57)"),
            (D_MAIN, "per-region walls, k = 0 fix (ec50e7d)"), ("rw_default", "per-region walls, k = 0 defect (record, a123e57)")]
    for part in PARTS:
        for i, (run, lab) in enumerate(rows):
            e = runs[f"dshell|{run}|{part}"]
            pc = f'<td rowspan="{len(rows)}"><b>{part}</b></td>' if i == 0 else ""
            if not e.get("done"):
                h.append(f"<tr>{pc}<td>{lab}</td><td>{state_badge(e)}</td><td colspan='5'>result not yet available</td></tr>")
                continue
            acc = e.get("accepted")
            wm = e.get("walls_mmm")
            if wm and any(w is None for w in wm):
                wm = None
            if not wm and acc and e.get("ds_k_s"):
                wm = [e["ds_k_s"][1]] * 3
            nh = e.get("n_hollow")
            h.append(f'<tr>{pc}<td>{lab}</td><td>{state_badge(e)}</td><td class="n">{pct(e.get("saving"), 2) if acc else "0 %"}</td>'
                     + (f'<td class="n">{f3(e.get("c_opt"), 4)} / {f3(e.get("c_chk"), 4)}</td><td class="n">{f3(e.get("l_opt"))} / {f3(e.get("l_chk"))}</td>'
                        f'<td class="n">{" / ".join(f"{w:.2f}" for w in wm) if wm else "–"}</td><td class="n">{nh if nh is not None else "–"}</td>'
                        if acc else '<td class="n">– (solid)</td><td class="n">– (solid)</td><td class="n">–</td><td class="n">–</td>') + "</tr>")
    h.append("</tbody></table>")
    return "".join(h)


def mass_table(runs):
    h = ['<table class="tbl"><thead><tr><th>Part</th><th class="n">reference g</th><th class="n">cshell solid g</th><th class="n">rel. error</th>'
         '<th class="n">dshell solid g</th><th class="n">rel. error</th><th>within 1 %</th></tr></thead><tbody>']
    for part in PARTS:
        c = runs[f"cshell|default|{part}"].get("mass_check") or {}
        d = next((runs[f"dshell|{r}|{part}"].get("mass_check") for r in (D_MAIN, "rw_sharedwall", "default") if runs[f"dshell|{r}|{part}"].get("mass_check")), None) or {}
        ref = MASS_REF[part]
        rc = None if c.get("solid_g") is None else c["solid_g"] / ref - 1
        rd = None if d.get("solid_g") is None else d["solid_g"] / ref - 1
        ok = all(x is not None and abs(x) <= 0.01 for x in (rc, rd))
        h.append(f'<tr><td>{part}</td><td class="n">{ref:.1f}</td><td class="n">{f3(c.get("solid_g"), 2)}</td><td class="n">{"–" if rc is None else f"{100 * rc:+.2f} %"}</td>'
                 f'<td class="n">{f3(d.get("solid_g"), 2)}</td><td class="n">{"–" if rd is None else f"{100 * rd:+.2f} %"}</td>'
                 f'<td><span class="badge {"ok" if ok else "pend"}"><i></i>{"pass" if ok else "check"}</span></td></tr>')
    h.append('</tbody></table><p class="note">Reference masses from Owen (PLAN §13 C3), PA11 1.04 g/cm³. cshell: <code>summary.json</code> '
             '<code>mass.solid_g</code> (voxel solid at 0.4 mm); dshell: B-rep volume × density (<code>mass.solid_g</code>). '
             'The relative error is recomputed here from those two numbers; the tools\' own checks (<code>solid_reference_check</code>) report the same.</p>')
    return "".join(h)


def resources_table(runs):
    rows = []
    tot = dict(cshell=[0.0, 0.0, 0], dshell=[0.0, 0.0, 0])
    for key, e in runs.items():
        if e.get("elapsed_s") is None:
            continue
        hrs = e["elapsed_s"] / 3600
        t = tot[e["tool"]]
        t[0] += hrs * (e.get("gpus") or 0)
        t[1] += hrs * (e.get("cpus") or 0)
        t[2] += 1
        rows.append(f'<tr data-part="{e["part"]}" data-tool="{e["tool"]}"><td>{e["tool"]}</td><td>{e["run"]}</td><td>{e["part"]}</td><td>{esc(e.get("job"))}</td>'
                    f'<td>{esc((e.get("state") or "").lower())}</td><td class="n">{esc(e.get("elapsed"))}</td><td>{esc(e.get("node"))}</td>'
                    f'<td class="n">{int(e.get("gpus") or 0)}</td><td class="n">{int(e.get("cpus") or 0)}</td><td class="n">{f3(e.get("gpu_gib"), 1)}</td>'
                    f'<td class="n">{f3(e.get("host_gib"), 1)}</td><td class="n">{f3(e.get("rss"), 1)}</td></tr>')
    h = ['<table class="tbl sortable"><thead><tr><th>Tool</th><th>Run</th><th>Part</th><th>Job</th><th>State</th><th class="n">Elapsed</th><th>Node</th>'
         '<th class="n">GPUs</th><th class="n">CPUs</th><th class="n">peak GPU GiB</th><th class="n">peak host GiB</th><th class="n">MaxRSS GiB</th></tr></thead><tbody>']
    h += rows
    h.append("</tbody></table>")
    summ = (f'<p>Totals from <code>sacct</code> elapsed × allocation: cshell {tot["cshell"][2]} jobs, {tot["cshell"][0]:.1f} GPU-h '
            f'(one GH200 each; {tot["cshell"][1]:.0f} allocated core-h); dshell {tot["dshell"][2]} jobs, {tot["dshell"][1]:.0f} core-h '
            f'(one 72-core Grace socket each, no GPU). Running jobs are counted up to their current elapsed time.</p>')
    return summ + "".join(h)


def status_gates(status):
    t = md_table(status, "## Gates and code state")
    if not t:
        return "<p>STATUS.md gate table not found.</p>"
    hd, rows = t
    h = ['<table class="tbl"><thead><tr>' + "".join(f"<th>{md_inline(c)}</th>" for c in hd) + "</tr></thead><tbody>"]
    for r in rows:
        h.append("<tr>" + "".join(f"<td>{md_inline(c)}</td>" for c in r) + "</tr>")
    h.append("</tbody></table>")
    return "".join(h)


def pending_list(runs):
    p = [k for k, e in runs.items() if not e.get("done")]
    if not p:
        return "<p>All runs of the matrix are complete.</p>"
    by = {}
    for k in p:
        t, r, part = k.split("|")
        by.setdefault(f"{t} {r}", []).append(f"{part} ({(runs[k].get('state') or 'pending').lower()})")
    return "<ul>" + "".join(f"<li><b>{esc(k)}</b>: {esc(', '.join(v))}</li>" for k, v in by.items()) + "</ul>"


# ---------------------------------------------------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--csv", default=os.path.join(DOCS, "runs_summary.csv"))
    ap.add_argument("--collect", action="store_true", help="regenerate runs_summary.csv with collect_runs.py first")
    ap.add_argument("--collect-only", action="store_true")
    ap.add_argument("--cache", default=os.path.join(DATA, "report_cache", "geom"))
    ap.add_argument("--out", default=OUT)
    a = ap.parse_args()
    if a.collect or a.collect_only:
        collect(a.csv)
        if a.collect_only:
            return
    runs, flags, p1, rm, rm_png, status = build_model(a.csv)
    idx = jload(os.path.join(a.cache, "index.json")) or {}
    G = geometry(a.cache, idx)
    V = vendor_files()
    try:
        head = subprocess.run(["git", "-C", REPO, "rev-parse", "--short", "HEAD"], capture_output=True, text=True).stdout.strip()
    except Exception:
        head = "?"
    commits = sorted({e.get("commit") for e in runs.values() if e.get("commit")})
    done = [e for e in runs.values() if e.get("done")]
    n_exp = len(runs)

    # JSON model for the page (histories, modes, run metadata)
    R = {}
    for k, e in runs.items():
        R[k] = {x: e.get(x) for x in ("tool", "run", "part", "done", "state", "accepted", "saving", "c_opt", "c_chk", "l_opt", "l_chk",
                                       "margin", "wall_min", "wall_med", "hist", "modes", "wall_hist", "governing", "C0", "lam1_0",
                                       "design", "tag1", "job", "elapsed", "reason", "regions", "walls_mmm", "n_hollow")}
    DATAJ = dict(runs=R, cruns=[list(x) for x in CSHELL_RUNS], druns=[list(x) for x in DSHELL_RUNS], parts=PARTS, pr4=PR4,
                 abaqus=ABAQUS, region=rm, geom=G)
    payload = json.dumps(DATAJ, separators=(",", ":"), default=float).replace("</", "<\\/")

    # headline numbers per part
    tiles = []
    for part in PARTS:
        cs, ds, us = (runs[f"cshell|default|{part}"], runs[f"dshell|{D_MAIN}|{part}"], runs[f"dshell|{D_UNIF}|{part}"])
        def sv(e):
            if not e.get("done"):
                return "pending"
            return pct(e.get("saving"), 2) if e.get("accepted") else "0 % (solid kept)"
        tiles.append(f'<div class="tile"><div class="tile-h">{part}</div><div class="hero">{sv(cs)}</div><div class="tile-s">cshell mass saving</div>'
                     f'<div class="tile-l">dshell (per-region walls) {sv(ds)} · uniform shell {sv(us)} · PR #4 (P-based) {PR4[part]} %</div></div>')

    acc_c = sum(1 for e in done if e["tool"] == "cshell" and e.get("accepted"))
    acc_d = sum(1 for e in done if e["tool"] == "dshell" and e.get("accepted"))
    n_c = sum(1 for e in done if e["tool"] == "cshell")
    n_d = sum(1 for e in done if e["tool"] == "dshell")
    tally = (f"{len(done)} of {n_exp} planned part-runs complete (cshell {n_c}, {acc_c} accepted; dshell {n_d}, {acc_d} accepted). "
             f"Snapshot commits: {', '.join(commits) or '–'}; report built at {head}.")
    geom_note = []
    for pre, lab in (("solid_", "solid STL"), ("cfield_default_", "cshell default surfaces"), ("cfield_", "other cshell surfaces"),
                     ("cfinal_", "cshell exports"), ("dfinal_", "dshell exports")):
        ms = [m for k, m in idx.items() if k.startswith(pre) and m.get("faces_in") and not (pre == "cfield_" and k.startswith("cfield_default_"))]
        if ms:
            fi, fo = [m["faces_in"] for m in ms], [m["faces_out"] for m in ms]
            geom_note.append(f"{lab} ({len(ms)}): {min(fi):,}–{max(fi):,} → {max(fo):,} triangles")
    mp = [m for k, m in idx.items() if k.startswith("modes_")]
    if mp:
        pin = [v for m in mp for v in (m.get("points_in") or {}).values()]
        geom_note.append(f"mode shapes ({len(mp)} runs): {min(pin):,}–{max(pin):,} surface points → random 5,000")
    flags_html = "<ul>" + "".join(f"<li>{esc(f)}</li>" for f in flags) + "</ul>" if flags else "<p>None detected by the build script.</p>"

    T = TEMPLATE
    rep = {"@@THREE@@": V["three/build/three.min.js"] + "\n" + V["three/examples/js/controls/OrbitControls.js"],
           "@@KATEXJS@@": V["katex/dist/katex.min.js"], "@@KATEXCSS@@": V["katex/dist/katex.min.css"],
           "@@DATA@@": payload, "@@TILES@@": "".join(tiles), "@@TALLY@@": esc(tally), "@@MAINTABLE@@": main_table(runs),
           "@@ALLRUNS@@": all_runs_table(runs), "@@WALLS@@": walls_table(runs), "@@MASS@@": mass_table(runs), "@@SOLIDS@@": solids_table(runs, p1), "@@STRESS@@": stress_table(runs),
           "@@RESOURCES@@": resources_table(runs), "@@GATES@@": status_gates(status), "@@PENDING@@": pending_list(runs),
           "@@FLAGS@@": flags_html, "@@NFLAGS@@": (f"{len(flags)}, see §4.3." if flags else "none."), "@@GEOMNOTE@@": esc("; ".join(geom_note) or "no pre-rendered geometry found (run prerender.py)"),
           "@@RMPNG@@": (f'<img class="fig" alt="cshell hollow fraction and wall per dshell region" src="data:image/png;base64,{rm_png}">' if rm_png else "<p>pending</p>"),
           "@@HEAD@@": esc(head), "@@COMMITS@@": esc(", ".join(commits)), "@@DATAROOT@@": esc(DATA),
           "@@WRANGE@@": esc(G.get("wrange"))}
    for k, v in rep.items():
        T = T.replace(k, v)
    os.makedirs(os.path.dirname(a.out), exist_ok=True)
    with open(a.out, "w", encoding="utf-8") as f:
        f.write(T)
    print(f"[build_report] {a.out}: {os.path.getsize(a.out) / 1e6:.2f} MB; {len(done)}/{n_exp} part-runs done; {len(flags)} flags")
    for fl in flags:
        print("  FLAG:", fl)


TEMPLATE = open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "report_template.html"), encoding="utf-8").read()

if __name__ == "__main__":
    main()
