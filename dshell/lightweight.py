"""
Lightweight mode (objective.type = "lightweight", the default; PLAN_lightweighting §3.3):

    min V(k, s)   s.t.   g_c = ln(c / c*) + ln(1 + m) <= 0,   g_l = ln(1 + m) - ln(kappa_b lambda1 / lambda*) <= 0

Design (k, s): the first k regions of the R-ranked list (plus the mounts) stay solid, the rest are hollow with the
common wall s >= t_floor (manufacturing.t_min_mm, the resolution floor). V(k, s) is geometry only and rises with s
(the wall grows outward from the original surface); c and lambda1 come from one static solve plus one buckling solve
(an "evaluation"). c* and lambda* are the solid's values on the same grid (relative mode) unless requirements.c_star_Nmm /
requirements.lambda_star are given (absolute mode). No strength constraint: sigma_bar (the 0.995 von Mises quantile)
is reported as the yield and strength factors.

  1 reference   solid on the optimisation grid (c0, lambda1_0)                                   1 evaluation (extra)
  2 screen      n_screen k values over the feasible family (k = 0 always), each at s = t_floor and s_hi (the wall
                giving half of the k design's hollowable saving); ln c, ln lambda1 linear in ln s -> predicted s*(k), V*(k)
  3 refine      the n_refine k with the lowest V*: safeguarded secant / bisection on s for G = max(g_c, g_l) until the
                bracket is <= s_tol_mm or its mass gap <= mass_tol V0                       (budget max_fe_evaluations)
  4 check       best feasible design and the solid on the check grid (FE check.fe_factor * sdf_mm) with m = 0, and the
                design with m = 0 on the optimisation grid; on failure s is raised (up to check_steps times)
  5 decide      accept only if both grids pass with m = 0 and the mass saving is positive; else keep the solid

Per-region walls (search.walls = "per_region", the default; PLAN §13 C1; "shared" keeps the single wall above): after the
screen, the n_refine best k (by predicted V*, then by least violation) are optimised with one wall s_r in [t_floor,
max_offset_mm] per hollow region, d(x) = sum_r s_r w_r(x) (field.region_weights_active):
  a start      every wall at the screen's predicted s*(k) (else its upper screen wall), with exact gradients
  b OC resize  s_r <- s_r (B_r / B)^eta, B_r = (-dc/ds_r) / (dV/ds_r) the strain energy per unit mass of region r
               (B its volume-weighted mean), then one scalar scale of all walls (Newton on the binding requirement with
               the exact gradient, up to search.wall_scale_steps evaluations) so that it is just met
  c SLSQP      min V/V0 s.t. g_c <= -wall_g_tol, g_l <= -wall_g_tol, bounds on the scaled walls, exact gradients
               (dshell/sensitivity.py); at most search.max_wall_iterations FE evaluations per k (a-c together)
Then the best feasible design of all evaluations goes through the same check (4; on failure every wall is raised by one
factor) and decision (5).
"""
from __future__ import annotations

import os
import time
import traceback

import numpy as np
from scipy.optimize import brentq

from . import buckling, sensitivity, util


class _Budget(Exception):
    pass


def _peak_rss_gb():
    return util.peak_rss_gb()


class Lightweight:
    def __init__(self, run):
        self.r = run
        self.cfg = run.cfg
        self.fcache = {}
        self.evals = {}            # (k, round(s, 4)) -> (row, met)  on the optimisation grid
        self.rows = []
        self.counts = {"reference": 0, "screen": 0, "refine": 0, "uniform": 0, "check": 0, "check_opt": 0}
        self.budget = int(self.cfg["search"]["max_fe_evaluations"])
        self.n_budgeted = 0
        self.best_cell = None      # (key, met) whose cell arrays are kept
        self.wcache = {}           # k -> per-region wall weights (field.region_weights_active)
        self.grads = {}            # per-region evaluation key -> exact gradients (dV, dlnc, dlnlam)
        self.wall_used = {}        # k -> FE evaluations spent on its per-region walls
        self.walls_log = []        # per k: start, OC, scale, SLSQP summary

    @property
    def per_region(self):
        sc = self.cfg["search"]
        return sc.get("walls", "per_region") == "per_region" and sc.get("mode", "lightweight") != "uniform"

    # ---------------- requirements and constraints ----------------
    def requirements(self, c0, lam0):
        rq = self.cfg["requirements"]
        cs = rq.get("c_star_Nmm")
        ls = rq.get("lambda_star")
        return dict(c0=c0, lam0=lam0, c_star=float(cs) if cs is not None else c0,
                    lambda_star=float(ls) if ls is not None else self.kb * lam0,
                    c_mode="absolute" if cs is not None else "relative",
                    lambda_mode="absolute" if ls is not None else "relative", margin=self.m)

    @property
    def m(self):
        return float(self.cfg["requirements"]["margin"])

    @property
    def kb(self):
        return float(self.cfg["buckling"]["kappa_b"])

    def g(self, met, req, m):
        c, lam = met["compliance"], self.kb * met["lam1"]
        g_c = float(np.log(c / req["c_star"]) + np.log(1 + m))
        if not np.isfinite(req["lambda_star"]) or lam == np.inf:
            g_l = -np.inf                                   # no compressive instability required / present
        else:
            g_l = float(np.log(1 + m) - np.log(lam / req["lambda_star"]))
        return g_c, g_l

    # ---------------- geometry of the family ----------------
    def fields(self, k):
        if k not in self.fcache:
            r = self.r
            solid = set(r.order[:k]) | r.mount_ids
            tab = np.zeros(len(r.seg.regions) + 1, np.float32)
            for i in solid:
                tab[i] = 1.0
            hollow = [i for i in r.candidates if i not in solid]
            theta_a, rin_a = r.grid.design_fields_active(r.seg.label_ext_c, tab, r.rin, self.cfg["design"]["transition_mm"],
                                                         r.mount_zone_c, r.mount_mask_c if r.mount_ids else None)
            self.fcache[k] = (theta_a, rin_a, sorted(solid), hollow)
        return self.fcache[k]

    def volume(self, k, s):
        th, ri, _, _ = self.fields(k)
        return self.r.grid.volume_active(self.r.grid.psi_active(th, ri, s))

    def design(self, k, s, clean=True, walls=None):
        """Design (k, s) with the shared wall s, or with per-region walls (dict region id -> wall; s is then only a
        label, the median wall)."""
        g = self.r.grid
        th, ri, solid, hollow = self.fields(k)
        d_a, wd = None, None
        if walls is not None:
            wd = {int(i): float(walls[i] if i in walls else walls[str(i)]) for i in hollow}
            d_a = g.offset_active(self.weights(k), [wd[i] for i in hollow])
            mk = lambda forced: g.psi_active_walls(th, ri, d_a, forced)
        else:
            mk = lambda forced: g.psi_active(th, ri, s, forced)
        psi_a = mk(None)
        forced_a, filled, voids = None, 0.0, []
        if clean:
            full = g.full_psi(psi_a)
            fill, _, _ = g.small_voids(full, self.cfg["manufacturing"]["void_min_mm3"])
            if fill.any():
                forced_a = fill.ravel()[g.active]
                psi_a = mk(forced_a)
                filled = float(forced_a.sum() * g.h ** 3)
                full = g.full_psi(psi_a)
            _, voids, _ = g.small_voids(full, 0.0)
            del full
        return dict(k=k, solid=solid, hollow=hollow, s=float(s), psi_a=psi_a, forced_a=forced_a, voids=voids,
                    filled_mm3=filled, volume=g.volume_active(psi_a), original=False, theta_a=th, rin_a=ri, feasible=True,
                    walls=wd, d_a=d_a)

    def weights(self, k):
        """Per-region wall weights of family k (cached), with the shared-wall identity sum_r w_r = 1 - theta logged."""
        if k not in self.wcache:
            r = self.r
            th, _, _, hollow = self.fields(k)
            t0 = time.time()
            W = r.grid.region_weights_active(r.seg.label_ext_c, hollow, self.cfg["design"]["transition_mm"],
                                             r.mount_zone_c, r.mount_mask_c if r.mount_ids else None)
            err = float(np.max(np.abs(r.grid.offset_active(W, np.ones(len(hollow))) - (1.0 - th)))) if len(th) else 0.0
            r.log(f"  walls k = {k}: {len(hollow)} hollow regions, {sum(len(p) for p, _ in W) / 1e6:.2f}M weights, "
                  f"max |sum_r w_r - (1 - theta)| = {err:.1e} ({time.time() - t0:.0f} s)")
            self.wcache[k] = W
        return self.wcache[k]

    def sweep(self):
        """Per k: hollowable volume H_k, upper wall s_up (saving > 0 below it, capped at max_offset_mm), s_hi (half of
        H_k saved) and the saving at the floor. Geometry only."""
        r, cfg = self.r, self.cfg
        V0 = r.V0_field
        tf = float(cfg["manufacturing"]["t_min_mm"])
        smax = float(cfg["design"]["max_offset_mm"])
        rows = []
        Nc = len(r.order)
        for k in range(Nc):
            V_zero, V_floor, V_max = self.volume(k, 0.0), self.volume(k, tf), self.volume(k, smax)
            H = V0 - V_zero
            if V_max < V0:
                s_up = smax
            elif V_floor >= V0:
                s_up = float("nan")
            else:
                s_up = float(brentq(lambda s: self.volume(k, s) - V0, tf, smax, xtol=1e-3))
            target = V0 - 0.5 * H
            if V_floor >= target or not np.isfinite(s_up):
                s50 = float("nan")
            else:
                s50 = float(brentq(lambda s: self.volume(k, s) - target, tf, smax, xtol=1e-3)) if V_max > target else smax
            feas = bool(np.isfinite(s_up) and s_up > tf and V_floor < V0)
            th = self.fcache.pop(k, None)                 # keep the cache small: screen ks are rebuilt on demand
            del th
            rows.append(dict(k=k, n_hollow=Nc - k, s=s_up, s_upper=s_up, s50=s50, feasible=feas,
                             saving_at_floor=1 - V_floor / V0, hollowable_share=H / V0,
                             hollow_vol_share=sum(r.seg.by_id()[i]["vol_mm3"] for i in r.order[k:]) / V0))
        rows.append(dict(k=Nc, n_hollow=0, s=0.0, s_upper=0.0, s50=float("nan"), feasible=True, saving_at_floor=0.0,
                         hollowable_share=0.0, hollow_vol_share=0.0))
        return rows

    # ---------------- one evaluation ----------------
    def evaluate(self, k, s, stage, budgeted=True):
        key = (k, round(float(s), 4))
        if key in self.evals:
            return self.evals[key][0]
        if budgeted and self.n_budgeted >= self.budget:
            return None
        r = self.r
        d = self.design(k, s)
        label = f"k{k:02d}_s{s:.3f}"
        r.stage = stage
        try:
            met = r.analyse(d, label, buckle=True, warm=self.warm_opt)
        except Exception as e:
            r.log(f"  {label}: FE failed: {e}")
            r.notes.append(f"{label}: FE failed: {traceback.format_exc()}")
            return None
        finally:
            if budgeted:
                self.n_budgeted += 1
            self.counts[stage] = self.counts.get(stage, 0) + 1
        met.pop("_warm", None)
        row = self.row(k, d, met, self.req_opt, stage, "opt")
        r.history[-1].update(c_ratio=row["c_ratio"], lam_ratio=row["lam_ratio"])
        self.evals[key] = (row, met)
        self.rows.append(row)
        self._keep_cell(key, row, met)
        r.log(f"  [{stage}] k = {k:2d}, s = {s:.3f} mm: V/V0 = {row['V_ratio']:.4f}, c/c* = {row['c_ratio']:.4f}, "
              f"lambda1/lambda* = {row['lam_ratio']:.4f}, G = {row['G']:+.4f} {'feasible' if row['feasible'] else ''}"
              f"  ({row['fe_time']:.0f} s; {self.n_budgeted}/{self.budget})")
        return row

    def row(self, k, d, met, req, stage, grid):
        V0 = self.r.V0_field
        g_c, g_l = self.g(met, req, self.m)
        g0_c, g0_l = self.g(met, req, 0.0)
        bk = met.get("buckling") or {}
        conv = bool(met["converged"] and bk.get("converged", False))
        sh = bk.get("mode1_shares") or {}
        return dict(stage=stage, grid=grid, fe_mm=met.get("fe_mm"), k=k, s=d["s"], n_hollow=len(d["hollow"]),
                    volume=met["volume_field"], V_ratio=met["volume_field"] / V0, saving=1 - met["volume_field"] / V0,
                    mass_g=met["mass_g"], compliance=met["compliance"], c_ratio=met["compliance"] / req["c_star"],
                    lam1=met["lam1"], lam_ratio=self.kb * met["lam1"] / req["lambda_star"], g_c=g_c, g_lam=g_l,
                    G=max(g_c, g_l), feasible=bool(conv and max(g_c, g_l) <= 0), pass_m0=bool(conv and max(g0_c, g0_l) <= 0),
                    converged=conv, buck_iterations=bk.get("iterations"), buck_residual=bk.get("residual"),
                    mode1_strut=sh.get("strut"), mode1_joint=sh.get("joint"), mode1_mount=sh.get("mount"),
                    modes_near_bc=bk.get("flagged_near_bc"), K=met["K"], K_ratio=self.base["compliance"] / met["compliance"]
                    if grid == "opt" else None, P_ratio=None, J=None, sigma_q=met["sigma_q"],
                    yield_factor=met["yield_factor"], strength_factor=met["strength_factor"], lam_s=met["lam_s"],
                    lam_E=met["lam_E"], lam_L=met["lam_L"], filled_mm3=d.get("filled_mm3", 0.0),
                    n_voids=len(d.get("voids") or []), fe_time=met["fe_time"], buckling_time=met.get("buckling_time"),
                    ndof=met["ndof"], cg_iterations=met["cg_iterations"], solid_regions=d["solid"], hollow_regions=d["hollow"],
                    **self.wall_summary(d))

    @staticmethod
    def wall_summary(d):
        w = d.get("walls")
        if not w:
            return dict(walls=None, wall_min=None, wall_median=None, wall_max=None)
        v = np.array(list(w.values()), float)
        return dict(walls={str(i): float(x) for i, x in w.items()}, wall_min=float(v.min()),
                    wall_median=float(np.median(v)), wall_max=float(v.max()))

    def _keep_cell(self, key, row, met):
        """Keep the per-cell arrays only for the lightest feasible evaluation so far."""
        if not row["feasible"]:
            met["cell"] = None
            return
        if self.best_cell is None or row["volume"] < self.evals[self.best_cell][0]["volume"]:
            if self.best_cell is not None:
                self.evals[self.best_cell][1]["cell"] = None
            self.best_cell = key
        else:
            met["cell"] = None

    def k_rows(self, k):
        return sorted([v[0] for kk, v in self.evals.items() if kk[0] == k and v[0] is not None and v[0].get("walls") is None],
                      key=lambda x: x["s"])

    # ---------------- search stages ----------------
    def predict(self, k):
        """s*(k) from ln-ln fits of c and lambda1 through this k's evaluations, and V*(k)."""
        rows = self.k_rows(k)
        tf = float(self.cfg["manufacturing"]["t_min_mm"])
        s_up = self.sweep_by_k[k]["s_upper"]
        if not rows:
            return None
        if rows[0]["feasible"] and rows[0]["s"] <= tf + 1e-9:
            return tf
        if len(rows) < 2:
            return None
        a, b = rows[0], rows[-1]
        ls = np.log([a["s"], b["s"]])
        need = []
        for key, target, sign in (("c_ratio", -np.log(1 + self.m), +1), ("lam_ratio", np.log(1 + self.m), -1)):
            y = np.log([max(a[key], 1e-300), max(b[key], 1e-300)])
            if not np.all(np.isfinite(y)):
                continue
            slope = (y[1] - y[0]) / (ls[1] - ls[0])
            if sign * (y[0] - target) <= 0 and sign * (y[1] - target) <= 0:
                continue                                       # satisfied at both walls
            if sign * slope >= 0:                              # does not improve with s: cannot predict
                return s_up if b["feasible"] else None
            need.append(float(np.exp(ls[0] + (target - y[0]) / slope)))
        s_star = max([tf] + need)
        return s_star if s_star <= s_up else None

    def refine(self, k, stage="refine"):
        cfg = self.cfg["search"]
        tf = float(self.cfg["manufacturing"]["t_min_mm"])
        s_up = self.sweep_by_k[k]["s_upper"]
        V0 = self.r.V0_field
        s_pred = self.predict(k)
        tried_pred = False
        for _ in range(100):
            if self.n_budgeted >= self.budget:
                return
            rows = self.k_rows(k)
            feas = [x for x in rows if x["feasible"]]
            infe = [x for x in rows if not x["feasible"]]
            if feas and feas[0]["s"] <= tf + 1e-9:
                return                                          # feasible at the floor: the lightest wall of this k
            hi = min(feas, key=lambda x: x["s"]) if feas else None
            lo = max([x for x in infe if hi is None or x["s"] < hi["s"]], key=lambda x: x["s"], default=None)
            if hi is None:
                if not tried_pred and s_pred is not None and (not rows or s_pred > rows[-1]["s"] + 1e-6):
                    s_try, tried_pred = s_pred, True            # the screen's ln-ln prediction first
                else:
                    s_try = s_up if (not rows or rows[-1]["s"] < s_up - 1e-6) else None
                if s_try is None:
                    self.r.log(f"  refine k = {k}: infeasible up to the saving limit s = {s_up:.3f} mm")
                    return
            else:
                lo_s = lo["s"] if lo is not None else tf
                if lo is None:
                    s_try = tf                                  # floor not yet evaluated
                else:
                    if hi["s"] - lo_s <= cfg["s_tol_mm"] or (hi["volume"] - lo["volume"]) <= cfg["mass_tol"] * V0:
                        return
                    if not tried_pred and s_pred is not None and lo_s < s_pred < hi["s"]:
                        s_try = s_pred
                    else:
                        x0, x1 = np.log(lo_s), np.log(hi["s"])
                        y0, y1 = lo["G"], hi["G"]
                        s_try = float(np.exp(x0 - y0 * (x1 - x0) / (y1 - y0))) if np.isfinite(y0 + y1) and y1 != y0 else None
                        w = hi["s"] - lo_s
                        if s_try is None or not (lo_s + 0.1 * w <= s_try <= hi["s"] - 0.1 * w):
                            s_try = 0.5 * (lo_s + hi["s"])      # bisection safeguard
                    tried_pred = True
            if (k, round(float(s_try), 4)) in self.evals:
                return                                          # no new point to try (bracket exhausted)
            if self.evaluate(k, s_try, stage) is None:
                return

    def best_feasible(self):
        f = [v[0] for v in self.evals.values() if v[0]["feasible"]]
        return min(f, key=lambda x: x["volume"]) if f else None

    # ---------------- per-region walls (PLAN §13 C1) ----------------
    def evaluate_walls(self, k, svec, stage, budgeted=True):
        """FE + buckling + exact gradients of the per-region design (k, s-vector in fields(k) hollow order).
        Returns (row, grads) or (None, None) when the k's wall budget is spent or the FE fails."""
        r, cfg = self.r, self.cfg
        tf, smax = float(cfg["manufacturing"]["t_min_mm"]), float(cfg["design"]["max_offset_mm"])
        hollow = self.fields(k)[3]
        sv = np.clip(np.asarray(svec, float), tf, smax)
        key = (k, tuple(np.round(sv, 4).tolist()))
        if key in self.evals:
            return self.evals[key][0], self.grads.get(key)
        used = self.wall_used.get(k, 0)
        if budgeted and used >= int(cfg["search"]["max_wall_iterations"]):
            return None, None
        d = self.design(k, float(np.median(sv)), walls=dict(zip(hollow, sv)))
        label = f"k{k:02d}_w{used + 1:02d}"
        r.stage = stage
        t0 = time.time()
        try:
            met = r.analyse(d, label, buckle=True, warm=self.warm_opt, keep_state=True)
            st, warm = met.pop("_state"), met.pop("_warm", None)
            gr = self.gradients(k, d, met, st, warm)
            del st, warm
        except Exception as e:
            r.log(f"  {label}: FE failed: {e}")
            r.notes.append(f"{label}: FE failed: {traceback.format_exc()}")
            return None, None
        finally:
            self.wall_used[k] = used + 1
            self.counts[stage] = self.counts.get(stage, 0) + 1
        row = self.row(k, d, met, self.req_opt, stage, "opt")
        row.update(aggregate=gr["info"]["aggregate"], t_grad=gr["t"])
        ws = self.wall_summary(d)
        r.history[-1].update(c_ratio=row["c_ratio"], lam_ratio=row["lam_ratio"], n_hollow=len(hollow),
                             s_min=ws["wall_min"], s_median=ws["wall_median"], s_max=ws["wall_max"],
                             walls=";".join(f"{i}:{x:.4f}" for i, x in zip(hollow, sv)), lam_aggregate=gr["info"]["aggregate"],
                             adjoint_iterations=gr["info"]["adjoint_iterations"], t_grad_s=gr["t"],
                             t_static_s=r.history[-1]["t_static_s"])
        self.evals[key] = (row, met)
        self.grads[key] = gr
        self.rows.append(row)
        self._keep_cell(key, row, met)
        r.log(f"  [{stage}] k = {k:2d}, walls {ws['wall_min']:.3f}/{ws['wall_median']:.3f}/{ws['wall_max']:.3f} mm "
              f"(min/med/max): V/V0 = {row['V_ratio']:.4f}, c/c* = {row['c_ratio']:.4f}, lambda1/lambda* = "
              f"{row['lam_ratio']:.4f}, G = {row['G']:+.4f} {'feasible' if row['feasible'] else ''}  "
              f"({time.time() - t0:.0f} s, grad {gr['t']:.0f} s{', aggregate' if gr['info']['aggregate'] else ''}; "
              f"{self.wall_used[k]}/{cfg['search']['max_wall_iterations']})")
        return row, gr

    def gradients(self, k, d, met, st, warm):
        """dV/ds_r, d ln c/ds_r and d ln lambda1/ds_r (exact; aggregate for close modes) on the optimisation grid."""
        cfg, g = self.cfg, self.r.grid
        t0 = time.time()
        mesh = st["mesh"]
        b, mat, sc = cfg["buckling"], cfg["material"], cfg["search"]
        dV, J = sensitivity.wall_jacobian(g, d["theta_a"], d["rin_a"], d["d_a"], d["forced_a"], self.weights(k), None,
                                          mesh, st["fe_k"])
        bk = met.get("buckling") or {}
        if warm is not None and bk.get("mu"):
            mask = buckling.stress_mask(mesh, st["fixed_xyz"], b["exclude_bc_mm"], b["vf_min"])
            dc_e, dl_e, info = sensitivity.cell_sensitivities(mesh, st["sol"], mat["E_MPa"], mat["nu"], bk["mu"], warm.phi,
                                                              mask, agg_ratio=float(sc["aggregate_ratio"]),
                                                              p=float(sc["aggregate_p"]), adjoint_tol=float(cfg["fe"]["tol"]),
                                                              adjoint_maxiter=int(cfg["fe"]["maxiter"]))
        else:
            dc_e, _, info = sensitivity.cell_sensitivities(mesh, st["sol"], mat["E_MPa"], mat["nu"], [], None, None)
            dl_e = np.zeros(mesh.n_cells)
        return dict(dV=dV, dlnc=(J.T @ dc_e) / met["compliance"], dlnlam=J.T @ dl_e, info=info, t=time.time() - t0)

    def rank_for_walls(self, ks, pred):
        """k values for the per-region optimisation: predicted-feasible ones by V*(k), then by the least violation G at
        the screen's upper wall."""
        def key(k):
            if pred.get(k) is not None:
                return (0, self.volume(k, pred[k]))
            rows = self.k_rows(k)
            return (1, min([x["G"] for x in rows], default=np.inf))
        return sorted(ks, key=key)

    def optimise_walls(self, k, s0):
        from scipy.optimize import minimize
        r, cfg = self.r, self.cfg
        sc = cfg["search"]
        tf, smax = float(cfg["manufacturing"]["t_min_mm"]), float(cfg["design"]["max_offset_mm"])
        hollow = self.fields(k)[3]
        n = len(hollow)
        V0 = r.V0_field
        gtol = float(sc["wall_g_tol"])
        L = smax - tf
        rec = dict(k=k, n_hollow=n, s_start=float(s0), evaluations=0)
        self.walls_log.append(rec)
        self.wall_used[k] = 0
        r.log(f"  walls k = {k}: {n} hollow regions, start: every wall {s0:.3f} mm; budget {sc['max_wall_iterations']}")

        def ev(sv, stage="walls"):
            row, gr = self.evaluate_walls(k, sv, stage)
            if row is None:
                raise _Budget()
            return row, gr

        def Gval(row):
            return max(row["g_c"], max(row["g_lam"], -10.0))

        def Ggrad(row, gr):
            return gr["dlnc"] if row["g_c"] >= row["g_lam"] else -gr["dlnlam"]
        try:
            # a: start
            s_st = np.full(n, float(np.clip(s0, tf, smax)))
            row0, g0 = ev(s_st, "walls_start")
            # b: OC resize (strain energy per unit mass), then one scalar scale onto the binding requirement
            dV = g0["dV"]
            Bc = np.maximum(-g0["dlnc"] * row0["compliance"], 0.0)
            ok = dV > 1e-9 * V0
            s_oc = s_st.copy()
            if ok.any() and np.sum(dV[ok] * Bc[ok] / dV[ok]) > 0:
                B = Bc[ok] / dV[ok]
                Bm = float(np.sum(dV[ok] * B) / np.sum(dV[ok]))
                s_oc[ok] = np.clip(s_st[ok] * np.maximum(B / Bm, 1e-3) ** float(sc["wall_oc_eta"]), tf, smax)
            rec["s_oc"] = dict(min=float(s_oc.min()), median=float(np.median(s_oc)), max=float(s_oc.max()))
            # linear prediction of each constraint along s(alpha) = clip(alpha s_oc) from the start's gradients

            def glin(alpha):
                sa = np.clip(alpha * s_oc, tf, smax)
                return max(row0["g_c"] + g0["dlnc"] @ (sa - s_st),
                           max(row0["g_lam"], -10.0) - g0["dlnlam"] @ (sa - s_st))
            a_lo, a_hi = tf / s_oc.max(), smax / s_oc.min()
            if glin(a_hi) > -gtol:
                alpha = a_hi
            elif glin(a_lo) <= -gtol:
                alpha = a_lo
            else:
                for _ in range(60):
                    am = np.sqrt(a_lo * a_hi)
                    a_lo, a_hi = (am, a_hi) if glin(am) > -gtol else (a_lo, am)
                alpha = a_hi
            s_cur = np.clip(alpha * s_oc, tf, smax)
            row, gr = ev(s_cur, "walls_oc")
            for _ in range(int(sc["wall_scale_steps"])):       # Newton on ln alpha with the exact gradient
                G = Gval(row)
                if -0.02 <= G <= -gtol + 1e-12:
                    break
                free = (s_cur > tf + 1e-9) & (s_cur < smax - 1e-9)
                slope = float(Ggrad(row, gr)[free] @ s_cur[free])
                if not np.isfinite(slope) or abs(slope) < 1e-9:
                    break
                da = float(np.clip(-(G + 2 * gtol) / slope, -0.7, 0.7))
                s_new = np.clip(s_cur * np.exp(da), tf, smax)
                if np.allclose(s_new, s_cur):
                    break
                s_cur = s_new
                row, gr = ev(s_cur, "walls_oc")
            rec["scaled"] = dict(alpha=float(alpha), V_ratio=row["V_ratio"], G=row["G"], feasible=row["feasible"])
            # c: SLSQP on scaled walls x in [0, 1]
            cand = [v[0] for kk, v in self.evals.items() if kk[0] == k and v[0].get("walls") is not None]
            feas = [x for x in cand if x["feasible"]]
            st_row = min(feas, key=lambda x: x["volume"]) if feas else min(cand, key=lambda x: x["G"])
            x0 = np.clip((np.array([st_row["walls"][str(i)] for i in hollow]) - tf) / L, 0.0, 1.0)

            def S(x):
                return tf + L * np.clip(x, 0.0, 1.0)

            def fun(x):
                rw, g_ = ev(S(x))
                return rw["V_ratio"], g_["dV"] * L / V0

            def con(x):
                rw, _ = ev(S(x))
                return -np.array([rw["g_c"], max(rw["g_lam"], -10.0)]) - gtol

            def jac(x):
                rw, g_ = ev(S(x))
                return -np.vstack([g_["dlnc"], -g_["dlnlam"]]) * L
            res = minimize(fun, x0, jac=True, method="SLSQP", bounds=[(0.0, 1.0)] * n,
                           constraints=[dict(type="ineq", fun=con, jac=jac)],
                           options=dict(maxiter=int(sc["max_wall_iterations"]), ftol=float(sc["wall_ftol"])))
            rec["slsqp"] = dict(status=int(res.status), message=str(res.message), nit=int(res.nit))
            r.log(f"  walls k = {k}: SLSQP {res.message} ({res.nit} iterations)")
        except _Budget:
            spent = self.wall_used.get(k, 0) >= int(sc["max_wall_iterations"])
            msg = "wall budget spent" if spent else "FE evaluation failed (see notes)"
            rec["slsqp"] = dict(rec.get("slsqp") or {}, message=msg)
            r.log(f"  walls k = {k}: {msg} after {self.wall_used.get(k, 0)} evaluations")
        except Exception as e:                                  # an optimiser failure is logged; evaluations are kept
            rec["slsqp"] = dict(message=f"failed: {type(e).__name__}: {e}")
            r.log(f"  walls k = {k}: optimiser failed: {e}")
            r.notes.append(f"walls k = {k}: {traceback.format_exc()}")
        rows = [v[0] for kk, v in self.evals.items() if kk[0] == k and v[0].get("walls") is not None]
        feas = [x for x in rows if x["feasible"]]
        rec["evaluations"] = self.wall_used.get(k, 0)
        rec["best"] = None if not feas else {kk: min(feas, key=lambda x: x["volume"])[kk]
                                              for kk in ("V_ratio", "saving", "c_ratio", "lam_ratio", "wall_min",
                                                         "wall_median", "wall_max")}
        r.log(f"  walls k = {k}: " + (f"best feasible V/V0 = {rec['best']['V_ratio']:.4f} (walls "
                                      f"{rec['best']['wall_min']:.3f}/{rec['best']['wall_median']:.3f}/"
                                      f"{rec['best']['wall_max']:.3f} mm)" if feas else "no feasible design"))

    # ---------------- run ----------------
    def run(self):
        r, cfg = self.r, self.cfg
        t_all = time.time()
        open(os.path.join(r.out, "run_log.txt"), "w", encoding="utf-8").close()
        r.prov = util.provenance(cfg["step_file"], r.config_file)
        util.write_json(os.path.join(r.out, "config_used.json"), cfg)
        r.setup()
        tf = float(cfg["manufacturing"]["t_min_mm"])
        # ---- 1 reference ----------------------------------------------------------------------
        r.log("  reference: FE + buckling of the original solid (optimisation grid)")
        self.base_design = dict(solid=sorted(r.mount_ids | set(r.candidates)), hollow=[], s=0.0, original=True,
                                feasible=True, voids=[], filled_mm3=0.0)
        r.stage = "reference"
        r.base = self.base = r.analyse(self.base_design, "solid", buckle=True)
        self.counts["reference"] += 1
        if not r.base["converged"] or not np.isfinite(r.base["compliance"]):
            raise RuntimeError("baseline FE did not converge; check supports (is the part fully restrained?)")
        self.warm_opt = r.base.pop("_warm")
        self.req_opt = self.requirements(r.base["compliance"], r.base["lam1"])
        r.log(f"  reference: c0 = {r.base['compliance']:.5g} N mm, lambda1_0 = {r.base['lam1']:.5g} "
              f"({'converged' if r.base['buckling']['converged'] else 'NOT converged'}), mass {r.base['mass_g']:.2f} g; "
              f"c* = {self.req_opt['c_star']:.5g} ({self.req_opt['c_mode']}), lambda* = {self.req_opt['lambda_star']:.5g} "
              f"({self.req_opt['lambda_mode']}), margin {self.m}")
        Rmap = {x["id"]: x for x in r.base["per_region"]}
        for reg in r.seg.regions:
            pr = Rmap.get(reg["id"], {})
            reg["R"] = pr.get("R")
            reg["U_share"] = pr.get("U", 0.0) / max(sum(x.get("U", 0.0) for x in r.base["per_region"]), 1e-30)
        if cfg["search"]["rank_by"] == "R":
            key = lambda i: -(r.seg.by_id()[i].get("R") or 0.0)
        else:
            key = lambda i: (r.seg.by_id()[i].get("lam") or 0.0)
        r.order = sorted(r.candidates, key=key)
        # ---- family geometry ------------------------------------------------------------------
        t0 = time.time()
        r.sweep = self.sweep()
        self.sweep_by_k = {x["k"]: x for x in r.sweep}
        r._t("mass_sweep", t0)
        feas = [x["k"] for x in r.sweep[:-1] if x["feasible"]]
        r.log(f"  family over k = 0..{len(r.order)}: {len(feas)} k save mass at the floor t = {tf} mm "
              f"({time.time() - t0:.0f} s)")
        # ---- 2 screen -------------------------------------------------------------------------
        pred = {}
        uniform = cfg["search"].get("mode", "lightweight") == "uniform"
        if uniform:
            r.log("  uniform-shell comparator: every non-mount region hollow (k = 0), lightest feasible wall s")
            if not r.base["buckling"]["converged"]:
                r.log("  reference buckling did not converge: no search (the solid is kept)")
            elif 0 not in feas:
                r.log("  k = 0 saves no mass at the resolution floor")
            else:
                lo = self.evaluate(0, tf, "uniform")
                if lo is not None and not lo["feasible"]:
                    sw = self.sweep_by_k[0]
                    s_hi = sw["s50"]
                    if not np.isfinite(s_hi) or s_hi <= tf + 0.05 or s_hi >= sw["s_upper"]:
                        s_hi = 0.5 * (tf + sw["s_upper"])
                    self.evaluate(0, s_hi, "uniform")
                    self.refine(0, stage="uniform")
        elif feas and r.base["buckling"]["converged"]:
            n = int(cfg["search"]["n_screen"])
            ks = sorted({feas[int(round(i))] for i in np.linspace(0, len(feas) - 1, min(n, len(feas)))})
            for k in ks:
                sw = self.sweep_by_k[k]
                s_hi = sw["s50"]
                if not np.isfinite(s_hi) or s_hi <= tf + 0.05 or s_hi >= sw["s_upper"]:
                    s_hi = 0.5 * (tf + sw["s_upper"])
                lo = self.evaluate(k, tf, "screen")
                if lo is not None and lo["feasible"]:
                    pred[k] = tf
                    continue
                self.evaluate(k, s_hi, "screen")
                pred[k] = self.predict(k)
            for k in ks:
                p = pred.get(k)
                r.log(f"  screen k = {k}: predicted s* = {p if p is None else round(p, 3)} mm"
                      + (f", V*/V0 = {self.volume(k, p) / r.V0_field:.4f}" if p is not None else " (infeasible)"))
            # ---- 3 refine (shared wall) or per-region walls -----------------------------------
            if self.per_region:
                smax = float(cfg["design"]["max_offset_mm"])
                kk = self.rank_for_walls(ks, pred)[:int(cfg["search"]["n_refine"])]
                if 0 in ks and 0 not in kk:           # PLAN §3.3: k = 0 (all non-mount regions hollow) always tried;
                    kk.append(0)                      # rw_jointk08 MBB saved 6 % at k = 0 when default never tried it
                for k in kk:
                    s0 = pred.get(k)
                    if s0 is None:
                        rows_k = self.k_rows(k)
                        s0 = rows_k[-1]["s"] if rows_k else 0.5 * (tf + smax)
                    self.optimise_walls(k, min(max(s0, tf), smax))
            else:
                ranked = sorted([k for k in ks if pred.get(k) is not None], key=lambda k: self.volume(k, pred[k]))
                for k in ranked[:int(cfg["search"]["n_refine"])]:
                    self.refine(k)
        elif not r.base["buckling"]["converged"]:
            r.log("  reference buckling did not converge: no search (the solid is kept)")
        else:
            r.log("  no k saves mass at the resolution floor")
        best = self.best_feasible()
        # ---- 4 check --------------------------------------------------------------------------
        self.check = dict(enabled=bool(cfg["check"]["enabled"]), attempts=[])
        final = None
        reason = None
        if best is not None:
            final, reason = self.check_stage(best)
        elif r.base["buckling"]["converged"]:
            reason = "no hollow design meets c <= c*/(1+m) and lambda1 >= lambda*(1+m) within the budget"
            if pred and all(v is None for v in pred.values()):
                reason += (" (the ln-ln fits predict that every screened k needs a wall above the largest one that "
                           "still saves mass)")
        else:
            reason = "the solid's buckling analysis did not converge"
        accepted = final is not None
        # ---- 5 decide and write ---------------------------------------------------------------
        if accepted:
            fr = final
            wtxt = (f"s = {fr['s']:.3f} mm" if not fr.get("walls") else
                    f"per-region walls {fr['wall_min']:.3f}/{fr['wall_median']:.3f}/{fr['wall_max']:.3f} mm (min/median/max)")
            reason = (f"hollow design k = {fr['k']}, {wtxt} saves {100 * fr['saving']:.2f} % mass with "
                      f"c/c* = {fr['c_ratio']:.4f}, lambda1/lambda* = {fr['lam_ratio']:.4f} on the optimisation grid "
                      f"and both requirements met on the check grid")
        sel = final if accepted else best
        r.decision = dict(accepted=bool(accepted), best_k=sel["k"] if sel else None, best_s=sel["s"] if sel else None,
                          saving=sel["saving"] if sel else None, reason=reason, best_J=None,
                          best_walls=sel.get("walls") if sel else None)
        r.log(f"  decision: {'HOLLOW design accepted' if accepted else 'keep the original SOLID part'} -- {reason}")
        r.evaluations = self.rows
        best_t = None
        if sel is not None:
            key = self.key_of(sel)
            met = self.evals[key][1] if key in self.evals else None
            if met is None or met.get("cell") is None:
                met = self._reanalyse_cells(sel)
            best_t = (sel, self.design(sel["k"], sel["s"], walls=sel.get("walls")), met)
        r.lw_info = self.info(sel, accepted)
        t0 = time.time()
        r.write_outputs(best_t, accepted)
        self.export_step(accepted)
        r._t("outputs", t0)
        r.timings["total"] = time.time() - t_all
        r.lw_info["peak_rss_GB"] = _peak_rss_gb()
        r.write_info(best_t, accepted)
        if cfg["report"].get("modes", True):
            try:                                # first 3 buckling modes of the solid and the final design (report page)
                from . import modes
                fin, refs = modes.final_spec(r.lw_info)
                mj = modes.compute(r, fin, refs)
                r.lw_info["modes"] = {k: dict(lams=[m["lam"] for m in v["modes"]], tags=[m["label"] for m in v["modes"]],
                                              lam1_rel_diff=v.get("lam1_rel_diff")) for k, v in mj["designs"].items()}
                r.write_info(best_t, accepted)
            except Exception:
                r.log("  modes failed:\n" + traceback.format_exc())
        if cfg["report"]["enabled"]:
            try:
                from . import report
                t0 = time.time()
                report.write_report(r.out, dpi=cfg["report"]["dpi"], verbose=r.v)
                r.timings["report"] = time.time() - t0
                r.write_info(best_t, accepted)
            except Exception:
                r.log("  report failed:\n" + traceback.format_exc())
        r.log(f"[dshell] done in {time.time() - t_all:.0f} s -> {r.out}")
        return r.decision

    def key_of(self, row):
        if row.get("walls"):
            hollow = self.fields(row["k"])[3]
            return (row["k"], tuple(np.round([row["walls"][str(i)] for i in hollow], 4).tolist()))
        return (row["k"], round(row["s"], 4))

    def _reanalyse_cells(self, row):
        """Cell arrays of the selected design (normally kept; recomputed if they were dropped)."""
        self.r.stage = "selected"
        met = self.r.analyse(self.design(row["k"], row["s"], walls=row.get("walls")), "selected", buckle=False)
        return met

    def check_stage(self, best):
        r, cfg = self.r, self.cfg
        k, s = best["k"], best["s"]
        s_up = self.sweep_by_k[k]["s_upper"]
        tf, smax = float(cfg["manufacturing"]["t_min_mm"]), float(cfg["design"]["max_offset_mm"])
        hollow = self.fields(k)[3]
        sv = np.array([best["walls"][str(i)] for i in hollow]) if best.get("walls") else None
        gr = self.grads.get(self.key_of(best)) if sv is not None else None
        if not cfg["check"]["enabled"]:
            self.check["note"] = "check grid disabled: acceptance on the optimisation grid only (m = 0)"
            return (best, None) if best["pass_m0"] and best["saving"] > 0 else (None, "no saving")
        kc = int(cfg["check"]["fe_factor"])
        r.log(f"  check: solid and design on the check grid (FE {kc * r.grid.h:.2f} mm)")
        r.stage = "check"
        base_c = r.analyse(self.base_design, "solid_check", fe_k=kc, buckle=True)
        self.counts["check"] += 1
        warm_c = base_c.pop("_warm")
        self.base_check = base_c
        self.req_check = self.requirements(base_c["compliance"], base_c["lam1"])
        self.check["reference"] = dict(c0=base_c["compliance"], lam1_0=base_c["lam1"], fe_mm=base_c["fe_mm"],
                                       ndof=base_c["ndof"], converged=bool(base_c["buckling"]["converged"]),
                                       buckling_iterations=base_c["buckling"]["iterations"], fe_time=base_c["fe_time"])
        if not base_c["buckling"]["converged"]:
            return None, "the solid's buckling analysis on the check grid did not converge"
        opt_row = best
        why = None
        for attempt in range(int(cfg["search"]["check_steps"]) + 1):
            d = self.design(k, s, walls=None if sv is None else dict(zip(hollow, sv)))
            r.stage = "check"
            met = r.analyse(d, f"k{k:02d}_s{s:.3f}_check", fe_k=kc, buckle=True, warm=warm_c)
            met.pop("_warm", None)
            self.counts["check"] += 1
            crow = self.row(k, d, met, self.req_check, "check", "check")
            r.history[-1].update(c_ratio=crow["c_ratio"], lam_ratio=crow["lam_ratio"])
            met["cell"] = None
            self.rows.append(crow)
            if attempt > 0:
                opt_row = (self.evaluate(k, s, "check_opt", budgeted=False) if sv is None else
                           self.evaluate_walls(k, sv, "check_opt", budgeted=False)[0])
            ok_opt = bool(opt_row is not None and opt_row["pass_m0"])
            ok_chk = crow["pass_m0"]
            self.check["attempts"].append(dict(s=s, walls=crow.get("walls"), check_c_ratio=crow["c_ratio"], check_lam_ratio=crow["lam_ratio"],
                                               check_pass=ok_chk, opt_pass=ok_opt, saving=crow["saving"]))
            r.log(f"  check {attempt}: s = {s:.3f} mm: check grid c/c* = {crow['c_ratio']:.4f}, lambda1/lambda* = "
                  f"{crow['lam_ratio']:.4f} ({'pass' if ok_chk else 'FAIL'}); optimisation grid (m = 0) "
                  f"{'pass' if ok_opt else 'FAIL'}")
            if ok_chk and ok_opt:
                if opt_row["saving"] <= 0:
                    return None, "the design that passes both grids saves no mass"
                return opt_row, None
            if sv is not None:                    # per-region walls: raise every wall by one factor
                viol, slope = 0.0, 1.0
                for key_, sign, gk in (("c_ratio", 1, "dlnc"), ("lam_ratio", -1, "dlnlam")):
                    v = sign * np.log(max(crow[key_], 1e-300))
                    if opt_row is not None:
                        v = max(v, sign * np.log(max(opt_row[key_], 1e-300)))
                    if v > viol:
                        viol = v
                        sl = abs(float(gr[gk] @ sv)) if gr is not None else 0.0
                        slope = sl if sl > 1e-3 else 1.0
                f = max(float(np.exp(1.25 * viol / slope)), 1.0 + float(cfg["search"]["s_tol_mm"]) / max(float(sv.mean()), tf))
                sv_new = np.minimum(sv * f, smax)
                why = (f"check grid c/c* = {crow['c_ratio']:.4f}, lambda1/lambda* = {crow['lam_ratio']:.4f} with walls x "
                       f"{f:.3f}" + ("" if ok_opt else "; optimisation grid fails with m = 0"))
                if np.all(sv >= smax - 1e-9) or attempt == int(cfg["search"]["check_steps"]):
                    break
                sv, s = sv_new, float(np.median(sv_new))
                continue
            # raise the wall: violation / local ln-ln slope of the violated constraint(s) of this k (opt grid)
            viol, slope = 0.0, 1.0
            for key_, sign in (("c_ratio", 1), ("lam_ratio", -1)):
                v = sign * np.log(max(crow[key_], 1e-300))
                if opt_row is not None:
                    v = max(v, sign * np.log(max(opt_row[key_], 1e-300)))
                if v > viol:
                    rows = self.k_rows(k)
                    near = sorted(rows, key=lambda x: abs(np.log(x["s"] / s)))[:2]
                    if len(near) == 2 and near[0]["s"] != near[1]["s"]:
                        sl = abs(np.log(near[0][key_] / near[1][key_]) / np.log(near[0]["s"] / near[1]["s"]))
                        slope = sl if sl > 1e-3 else 1.0
                    viol = v
            s_new = max(s * float(np.exp(1.25 * viol / slope)), s + float(cfg["search"]["s_tol_mm"]))
            why = (f"check grid c/c* = {crow['c_ratio']:.4f}, lambda1/lambda* = {crow['lam_ratio']:.4f} at s = {s:.3f} mm"
                   + ("" if ok_opt else "; optimisation grid fails with m = 0"))
            if s_new > s_up or attempt == int(cfg["search"]["check_steps"]):
                break
            s = s_new
        return None, "the best design fails the acceptance check: " + why

    def export_step(self, accepted):
        r, cfg = self.r, self.cfg
        if not cfg["export"]["step"]:
            return
        out = os.path.join(r.out, "final_design.step")
        try:
            if accepted:
                from . import geometry
                t0 = time.time()
                info = geometry.mesh_to_step(os.path.join(r.out, "final_design.stl"), out,
                                             int(cfg["export"]["step_max_triangles"]))
                r.lw_info["step_export"] = dict(info, time_s=time.time() - t0)
                if getattr(r, "best_mesh_full", None) is not None:
                    from . import export
                    r.final_mesh_info = export.summary_block(r.best_mesh_full, info)
                r.log(f"  STEP export: {info} ({time.time() - t0:.0f} s)")
            else:
                import shutil
                shutil.copyfile(cfg["step_file"], out)
                r.lw_info["step_export"] = dict(source="original STEP (solid kept)")
        except Exception as e:
            r.log(f"  STEP export failed: {e}")
            r.notes.append("STEP export failed: " + traceback.format_exc())
            r.lw_info["step_export"] = dict(error=str(e))

    def info(self, sel, accepted):
        def strip(req):
            return {k: (float(v) if isinstance(v, (float, np.floating)) else v) for k, v in req.items()}
        k0 = [v[0] for kk, v in self.evals.items() if kk[0] == 0 and v[0]["feasible"] and not v[0].get("walls")]
        uni = min(k0, key=lambda x: x["volume"]) if k0 else None
        rb = self.base.get("buckling") or {}
        return dict(
            requirements=dict(optimisation_grid=strip(self.req_opt), check_grid=strip(getattr(self, "req_check", {}) or {}),
                              kappa_b=self.kb, margin=self.m),
            reference=dict(c0=self.base["compliance"], lam1_0=self.base["lam1"], fe_mm=self.base.get("fe_mm"),
                           buckling_converged=rb.get("converged"), buckling_iterations=rb.get("iterations"),
                           buckling_residual=rb.get("residual"), lams=rb.get("lams"), mode1_shares=rb.get("mode1_shares"),
                           modes_near_bc=rb.get("flagged_near_bc"), yield_factor=self.base["yield_factor"],
                           strength_factor=self.base["strength_factor"], sigma_q=self.base["sigma_q"],
                           lambda_Y=self.base["yield_factor"], lambda_S=self.base["strength_factor"],
                           strength_factor_names="lambda_Y = sigma_y/sigma_bar (yield_factor), lambda_S = "
                                                 "sigma_UTS/sigma_bar (strength_factor)"),
            check=self.check, accepted=bool(accepted),
            selected=None if sel is None else {k: sel.get(k) for k in ("k", "s", "V_ratio", "saving", "mass_g", "c_ratio",
                                                                       "lam_ratio", "lam1", "compliance", "yield_factor",
                                                                       "strength_factor", "sigma_q", "hollow_regions",
                                                                       "walls", "wall_min", "wall_median", "wall_max")},
            selected_lambda_Y_S=None if sel is None else [sel.get("yield_factor"), sel.get("strength_factor")],
            walls=dict(mode="per_region" if self.per_region else "shared", per_k=self.walls_log,
                       budget_per_k=int(self.cfg["search"]["max_wall_iterations"]) if self.per_region else None),
            uniform_shell=None if uni is None else {k: uni[k] for k in ("s", "V_ratio", "saving", "c_ratio", "lam_ratio")},
            evaluations=dict(counts=self.counts, budget=self.budget, budgeted_used=self.n_budgeted))


def run_lightweight(run):
    return Lightweight(run).run()


def reference(config_path_or_dict, overrides=None, fe_factors=None):
    """c0 and lambda1_0 of the original solid on the optimisation grid and the check grid (no search).
    Writes <run dir>/reference.json and history.csv; returns the dict."""
    from . import config as config_mod
    from .optimise import Run
    cfg = config_mod.load(config_path_or_dict, overrides)
    r = Run(cfg, config_path_or_dict if isinstance(config_path_or_dict, str) else None)
    open(os.path.join(r.out, "run_log.txt"), "w", encoding="utf-8").close()
    r.setup()
    r.stage = "reference"
    base = dict(solid=sorted(r.mount_ids | set(r.candidates)), hollow=[], s=0.0, original=True, feasible=True, voids=[],
                filled_mm3=0.0)
    out = dict(name=cfg["name"], provenance=util.provenance(cfg["step_file"], r.config_file), grids=[])
    for kf in fe_factors or [cfg["grid"]["fe_factor"], cfg["check"]["fe_factor"]]:
        t0 = time.time()
        met = r.analyse(base, f"solid_fe{kf}", fe_k=kf, buckle=True)
        met.pop("_warm", None)
        bk = met["buckling"]
        g = dict(fe_factor=kf, fe_mm=met["fe_mm"], c0=met["compliance"], K0=met["K"], lam1_0=met["lam1"], lams=bk["lams"],
                 buckling_converged=bk["converged"], eig_iterations=bk["iterations"], eig_residual=bk["residual"],
                 mode1_shares=bk["mode1_shares"], mode_near_bc_share=bk["mode_near_bc_share"], ndof=met["ndof"],
                 n_cells=met["n_cells"], pcg_iterations=met["cg_iterations"], sigma_q=met["sigma_q"],
                 yield_factor=met["yield_factor"], strength_factor=met["strength_factor"],
                 t_static_s=met["fe_time"] - met["buckling_time"], t_eig_s=met["buckling_time"], t_total_s=time.time() - t0,
                 peak_rss_GB=util.peak_rss_gb(), mass_g=met["mass_g"])
        out["grids"].append(g)
        r.log(f"  reference FE {g['fe_mm']:.2f} mm: c0 = {g['c0']:.6g} N mm, lambda1_0 = {g['lam1_0']:.6g}, "
              f"{g['ndof']} DOF, static {g['t_static_s']:.0f} s, eigen {g['t_eig_s']:.0f} s, peak {g['peak_rss_GB']:.1f} GB")
    out["peak_rss_GB"] = util.peak_rss_gb()
    util.write_json(os.path.join(r.out, "reference.json"), out)
    util.write_csv(os.path.join(r.out, "history.csv"), r.history)
    return out
