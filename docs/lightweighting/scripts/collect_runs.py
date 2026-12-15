"""Collect the study's run matrix (PLAN §11 A4) into docs/lightweighting/runs_summary.csv.

For every array-task log `logs/lwr_<tool>_<jobid>_<task>.out` under the given snapshot directories, read the header line
"[lwr] task N: <name> part <part> ...", find the run directory runs_<tool>/LWR/<name>/<Part>/, and join:
  - Slurm accounting (sacct): job id, node, state, elapsed, CPUs, GPUs, MaxRSS;
  - summary.json: decision, mass saving, c/c*, λ1/λ* on both grids, c*, λ*, reference modes, yield/strength factors,
    peak GPU/host memory, phase times (cshell); dshell keys are read when present (same names where they exist).
Usage: python collect_runs.py <snapshot dir> [<snapshot dir> ...] [--out docs/lightweighting/runs_summary.csv]
"""
import argparse
import csv
import glob
import json
import os
import re
import subprocess

PARTS = {"cantilever": "Cantilever", "l_bracket": "L-bracket", "mbb": "MBB"}
HEAD = re.compile(r"\[lwr\] task (\d+): (\S+) part (\S+)")


def sacct(jobid):
    try:
        out = subprocess.run(["sacct", "-j", jobid, "-n", "-P", "-X", "--format",
                              "JobID,State,Elapsed,ElapsedRaw,NodeList,AllocCPUS,AllocTRES"],
                             capture_output=True, text=True, timeout=60).stdout.strip().splitlines()
        rss = subprocess.run(["sacct", "-j", jobid, "-n", "-P", "--format", "MaxRSS"],
                             capture_output=True, text=True, timeout=60).stdout.split()
    except Exception:
        return {}
    if not out:
        return {}
    jid, state, el, elr, node, cpus, tres = out[0].split("|")
    gpus = re.search(r"gres/gpu=(\d+)", tres)

    def kib(x):
        m = re.match(r"([\d.]+)([KMG]?)", x)
        return float(m.group(1)) * {"": 1 / 1024, "K": 1, "M": 1024, "G": 1024 ** 2}[m.group(2)] if m else 0.0
    return dict(job=jid, state=state, elapsed=el, elapsed_s=int(elr or 0), node=node, cpus=int(cpus or 0),
                gpus=int(gpus.group(1)) if gpus else 0,
                max_rss_gib=round(max([kib(r) for r in rss] or [0]) / 1024 ** 2, 2))


def g(d, *ks):
    for k in ks:
        if not isinstance(d, dict):
            return None
        d = d.get(k)
    return d


def run_row(tool, snap, log):
    with open(log, errors="replace") as f:
        m = next((HEAD.search(l) for l in f if HEAD.search(l)), None)
    if m is None:
        return None
    task, name, part = m.groups()
    jid = re.search(r"_(\d+_\d+)\.out$", log).group(1)
    rd = os.path.join(snap, f"runs_{tool}", "LWR", name, PARTS.get(part, part))
    S = {}
    if os.path.exists(os.path.join(rd, "summary.json")):
        S = json.load(open(os.path.join(rd, "summary.json")))
    o, s = S.get("opt") or {}, S.get("shift") or S.get("check") or {}
    row = dict(tool=tool, run=name, part=PARTS.get(part, part), run_dir=os.path.realpath(rd),
               commit=open(os.path.join(snap, "COMMIT")).read().strip() if os.path.exists(os.path.join(snap, "COMMIT")) else "",
               accepted=g(S, "decision", "accepted"), reason=g(S, "decision", "reason"),
               mass_saving=g(S, "mass", "saving") if g(S, "mass", "saving") is not None else o.get("J"),
               c_ratio_opt=o.get("c_ratio"), lam1_ratio_opt=o.get("lam1_ratio"),
               c_ratio_check=s.get("c_ratio"), lam1_ratio_check=s.get("lam1_ratio"),
               c_star=o.get("c_star"), lam_star=o.get("lam_star"), c_star_mode=o.get("c_star_mode"),
               lam_star_mode=o.get("lam_star_mode"), C0=o.get("C0"), lam1_0=o.get("lam1_0"),
               yield_factor=o.get("yield_factor"), strength_factor=o.get("strength_factor"),
               yield_factor0=o.get("yield_factor0"), strength_factor0=o.get("strength_factor0"),
               wall_min=g(S, "export", "wall", "min"), wall_median=g(S, "export", "wall", "median"),
               peak_gpu_gib=g(S, "peak", "gpu_gib"), peak_host_gib=g(S, "peak", "host_gib"),
               history=os.path.exists(os.path.join(rd, "history.csv")))
    if "lightweight result" in S:                       # dshell summary.json layout
        L, C = S.get("lightweight result") or {}, S.get("constraints (final design)") or {}
        Q, T = S.get("requirements") or {}, S.get("strength (reported only, not a constraint)") or {}
        Rf = S.get("reference solid") or {}
        modes = (Q.get("c* mode / lambda* mode") or [None, None])
        row.update(accepted=L.get("accepted", (S.get("decision") or {}).get("outcome", "").startswith("HOLLOW")),
                   reason=g(S, "decision", "reason"), mass_saving=L.get("mass saving", 0.0),
                   c_ratio_opt=C.get("c/c* (opt grid)"), lam1_ratio_opt=C.get("lambda1/lambda* (opt grid)"),
                   c_ratio_check=C.get("c/c* (check grid)"), lam1_ratio_check=C.get("lambda1/lambda* (check grid)"),
                   c_star=Q.get("c* (opt grid) N mm"), lam_star=Q.get("lambda* (opt grid)"), c_star_mode=modes[0],
                   lam_star_mode=modes[1], C0=Rf.get("c0 N mm"), lam1_0=Rf.get("lambda1_0"),
                   yield_factor=T.get("final yield factor"), strength_factor=T.get("final strength factor"),
                   yield_factor0=T.get("solid yield factor sigma_y/sigma_bar"),
                   strength_factor0=T.get("solid strength factor sigma_UTS/sigma_bar"),
                   design=C.get("final design") or "solid", first_mode_tag=C.get("first-mode tag"),
                   wall_min=(L.get("design k / wall s mm") or [None, None])[1] if L.get("accepted") else None)
    row.update(sacct(jid))
    return row


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("snapshots", nargs="+")
    ap.add_argument("--out", default="docs/lightweighting/runs_summary.csv")
    a = ap.parse_args()
    rows = []
    for snap in a.snapshots:
        for tool in ("cshell", "dshell"):
            for log in sorted(glob.glob(os.path.join(snap, "logs", f"lwr_{tool}_*_*.out"))):
                r = run_row(tool, snap, log)
                if r:
                    rows.append(r)
    keys = list(dict.fromkeys(k for r in rows for k in r))
    with open(a.out, "w", newline="") as f:
        w = csv.DictWriter(f, fieldnames=keys)
        w.writeheader()
        w.writerows(rows)
    print(f"{len(rows)} runs -> {a.out}")


if __name__ == "__main__":
    main()
