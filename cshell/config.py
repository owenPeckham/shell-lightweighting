"""cshell run configuration: defaults, JSON loading and validation (THEORY §10.2).

Same `supports`, `loads`, `material`, `mounts` keys and face selectors as dshell (see dshell/config.py). Every key has a
default except `step_file`, `supports` and `loads`. Phase-indexed lists (`stress_p`, `softmin_beta`, `radius_mm`,
`max_iter`, `sliver_weight`, `grid.phases`) give one value per continuation phase; a two-element entry is a linear
ramp over that phase. Units: mm, N, MPa, g/cm³.
"""
from __future__ import annotations

import copy
import json
import math
import os

from dshell.config import _merge

DEFAULTS = {
    "name": None,
    "step_file": None,
    "output_dir": "runs_cshell",
    "supports": [],                    # face selectors; all DOF clamped (R3, minimum-stiffness bolt-hole case)
    "loads": [],                       # [{"faces": selector, "force_N": [fx, fy, fz]}]; summed as one case (D3)
    "material": {"E_MPa": 1760.0, "nu": 0.42, "density_g_cm3": 1.04, "strength_MPa": 36.6,
                 "yield_MPa": 36.6, "uts_MPa": 48.3},   # PA11 (Owen 2026-12-14): reported yield/strength factors only
    # Requirements (docs/lightweighting/PLAN.md R1-R3): lightweight mode minimises mass s.t. c/c* ≤ 1/(1+margin) and
    # λ1/λ* ≥ 1+margin. c*, λ* null = relative: the solid analysed by the same pipeline on the same grid; numbers =
    # absolute (N·mm; λ1 raw, no knock-down). Acceptance: both with margin 0 on both grids and a positive mass saving.
    "requirements": {"margin": 0.02, "c_star_Nmm": None, "lambda_star": None,
                     "lambda1_damping": 0.5,
                     "capacity": "lambda1"},
    # Reference masses of the solid Fusion parts (thesis): summary.json checks the solid against these (by config
    # name) within solid_mass_tol (relative; voxel vs CAD volume). Parts not listed are not checked.
    "checks": {"solid_mass_ref_g": {"Cantilever": 63.5, "L-bracket": 43.7, "MBB": 88.8}, "solid_mass_tol": 0.01},     # "lambda1" (default) | "P": PR #4's P/P0 ≥ 1+m (soft-min of strength
                                                 # p-norm and buckling, relative to the solid) in place of λ1 ≥ (1+m)λ*     # γ = μ1/μ̃ normaliser of the λ1 p-norm: geometric damping per iterate
    # DfAM features off by default (PLAN R8); the minimum wall is a resolution floor, 3 elements of the finest FE grid
    # (3 × 0.4 mm = 1.2 mm), and v_min is numerics only (2 elements). Chapter 8 / previous values: t_min_mm 1.5 (MJF
    # printability), wall_bias_mm 0.2 (as-built wall), void_min_mm 3.0, void_min_mm3 30, export.escape_holes true.
    "manufacturing": {"t_min_mm": 1.2, "wall_bias_mm": 0.0, "outer_bias_mm": 0.0, "void_min_mm": 0.8,
                      "void_min_mm3": 0.5, "escape_holes_per_void": 2, "escape_hole_diameter_mm": 3.0,
                      "hole_clearance_mm": 0.5},   # with export.escape_holes: void width ≥ max(void_min, hole_d + clearance)
    "mounts": {"auto_analytic": True, "extra_faces": [], "min_blob_fraction": 0.01, "dilate_mm": 1.5},
    "design": {"allow_outward": True, "outward_extent_initial_mm": 4.0, "gap_mm": 1.0, "keep_out": [],
               "keep_out_clearance_mm": 0.5, "surface_edge_mm": 0.75, "closure_gamma": 0.75,
               "inset_soft_mm": 0.1,                             # D1: width of the smoothed (t_min − d)⁺ bound
               "closure_xi": 0.9,           # ξ̃ᵃ ≥ closure_xi is closed (C¹ projection; PLAN_single_run §4); null = linear
               "r_ma_smooth_mm": 1.0,       # Helmholtz radius smoothing r_MA before a^hi and closure (§2); 0 = off
               "closed_raw_depth": True,    # closed vertices (ξ̃ᵃ ≥ closed_thr): a = true section depth + γh_g (§8)
               "section_radius_mm": 3.0,    # section depth = max raw r_MA within this radius, smoothed (Context)
               "void_min_open": True,       # open voids ≥ void_min across: a ≤ r_MA − void_min/2 off the closure band
               "closure_band": 0.1,         # a blends open → closed over ξ̃ᵃ ∈ [closed_thr − band, closed_thr] (§8: 0.8-0.9)
               "closure_skirt_mm": 1.5,     # sr-v4: closure spreads over ~2 r_c of Γ_h (design.closure_skirt); 0 = off
               "taper": True,               # d → 0 (and a → closed) towards passive regions over r_f (§2); False = hard
               "taper_mm": None,            # taper length (mm): null = r_f (with taper true), 0 = hard step, L > 0 = L
               "uniform_wall": False},      # one wall thickness t over all hollow regions, d = 0 (ablation, §11 A2)
    "grid": {"phases": [{"h_e": 0.8, "h_g": 0.2}, {"h_e": 0.4, "h_g": 0.1}], "export_h_mm": 0.05,
             "rho_min": 1e-6, "tessellation_mm": 0.02, "active_margin_mm": 0.5,    # FE active-set dilation
             "geometry_device": "auto",     # band chain ψ → χ → ρ, V, pull-backs: "auto" (GPU if CUDA) | "cpu" | "gpu"
             "geometry_offload": True},     # GPU chain: release the band from the device during each FE evaluation
    "fe": {"engine": "twogrid",   # "twogrid" (fe_twogrid, matrix-free two-grid PCG; default in every phase, Owen
                                  # 2026-10-30: same speed as direct in phase A at 1/3 the GPU memory) | "direct"
                                  # (fe_sparse, cuDSS) | "auto" (direct fp64 if it fits and DOF <= auto_direct_max_dof)
           "auto_direct_max_dof": 2_000_000,
           "element_type": "q1_im", "backend": "auto",
           "precision": "auto",                             # direct cuDSS factor: "auto" | "fp64" | "fp32" (fe_sparse)
           "twogrid": {"coarse_precision": "auto",           # fp32 coarse factor, fp64 if fp32 breaks down
                       "degree": 5, "smoothing_range": 30.0,      # Chebyshev(Jacobi) smoother on [λmax/r, λmax]
                       "tol": 1e-10, "krylov_tol": 1e-2,          # PCG: exact solves / buckling Krylov expansion
                       "maxiter": 100, "nrhs": 7,                # PCG block width (work memory ∝ nrhs)
                       "deterministic": "off"}},         # "off" (atomics, fastest) | "kernels" | "full" (bitwise FE, ~2.5x slower)
    "capacity": {"stress_p": [6, 8, 10], "stress_q": 2, "stress_quantile": 0.995, "exclude_bc_mm": 2.0,
                 "exclude_rma_factor": 2.0,  # exclusion r_ex = max(exclude_bc_mm, factor·r_MA at the face) (§4)
                 "include_mounts": False, "buckling": True, "buckling_modes": 6, "buckling_p": 8,
                 "knockdown": 0.85, "softmin_beta": [8, 12, 16], "eig_tol": 1e-3, "min_density_geometric": 0.1},
    "objective": {"type": "lightweight",    # docs/lightweighting/PLAN.md (default): minimise V/V0 (no mass
                                            # restoration) s.t. c ≤ c*/(1+m), λ1 ≥ (1+m)λ* (`requirements`; MMA);
                                            # J reported = mass saving 1 − V/V0; stress reported only. "weighted" (PLAN_single_run
                                            # §8): J = w_K ln K/K0 + w_P ln P/P0, P the capacity soft-min of strength
                                            # and global buckling, at constant mass; "compliance" (§4): J = ln K/K0
                                            # with `constraints` relative to the solid, at constant mass
                  "constraints": [],                        # compliance type only: "buckling", "strength"
                  "constraint_scale": 0.01,                 # MMA sees g/scale (1 unit = 1 % violation)
                  "feasibility_tol": 0.01,                  # acceptance: a floor/constraint ratio may fall short by this
                                                            # fraction (1 %: K/K0 ≥ 0.99·floor); g ≤ −ln(1 − tol) in log
                  "w_stiffness": 0.5, "w_capacity": 0.5, "min_gain": 0.02, "floor_stiffness": 0.85,
                  "floor_capacity": 0.85,
                  "floor_strength": None,                   # weighted: optional per-mode floors (None = off), relative
                  "floor_buckling": None,                   # to the solid: σ_PN/σ_PN0 ≤ 1/f_S, λ_B/λ_B0 ≥ f_B (P/P0
                                                            # alone only binds the governing mode of the soft-min)
                  "floors_as_constraints": True},           # weighted: K/K0 ≥ floor_stiffness, P/P0 ≥ floor_capacity (MMA)
    "filter": {"radius_mm": [4.0, 3.0, 2.5],
               "passes": 2},                # ξ̃ = clip(Fⁿ ξ) (§2: n = 2 removes one-vertex cones)
    "growth": {"enabled": True,             # solid start: hollow-allowed set H = {R_v ≤ R_k} grows (§4)
               "phase": 0,                  # continuation phase that grows H; later phases keep it frozen
               "tol": 1e-3,                 # a step whose J gain is below tol counts towards patience
               "patience": None,            # consecutive low-gain steps that stop growth; None: every quantile runs (§8)
               "quantiles": [0.1, 0.2, 0.3, 0.4, 0.5, 0.6, 0.7, 0.8, 0.9, 1.0],
               "step_tol": 1e-4,            # a step ends when |ΔJ| between iterations < step_tol ...
               "max_iters_per_step": 25,    # ... or after this many MMA iterations
               "min_iters_per_step": 2,
               "samples": 16},              # through-thickness quadrature points of R_v
    "export": {"h_mm": 0.2, "device": "gpu",
               "closed_thr": 0.9,           # export closes vertices with ξ̃ᵃ ≥ closed_thr (= design.closure_xi)
               "escape_holes": False},      # §8/Owen 2026-11-01: escape holes optional; off: enclosed voids stay sealed
    "optimiser": {"method": "mma", "starts": ["solid"], "max_iter": [60, 80, 40],
                  "move": 0.1, "tol_x": 0.005, "tol_f": 1e-4, "mass_tol": 1e-4,
                  "sliver_weight": [0.0, [0.0, 0.05], 0.1], "seed": 0},
    "validation": {"body_fitted": True, "second_resolution": True},
    "report": {"enabled": True, "dpi": 130},
}


def load(path_or_dict, overrides: dict | None = None) -> dict:
    """Merge a JSON file (or dict) and optional overrides onto DEFAULTS, resolve paths, validate."""
    if isinstance(path_or_dict, dict):
        user, base_dir = path_or_dict, os.getcwd()
    else:
        with open(path_or_dict) as f:
            user = json.load(f)
        base_dir = os.path.dirname(os.path.abspath(path_or_dict))
    cfg = _merge(DEFAULTS, user)
    if overrides:
        cfg = _merge(cfg, overrides)
    if not cfg["step_file"]:
        raise ValueError("config: 'step_file' is required")
    for key in ("step_file", "output_dir"):
        if not os.path.isabs(cfg[key]):
            cfg[key] = os.path.normpath(os.path.join(base_dir, cfg[key]))
    if not cfg["name"]:
        cfg["name"] = os.path.splitext(os.path.basename(cfg["step_file"]))[0].replace(" ", "_")
    normalise_starts(cfg)
    validate(cfg)
    return cfg


# ---- start-name aliases (rename 2026-10-31: the discrete optimiser vshell -> dshell) --------------------------------
# The S2 start that maps the discrete optimiser's best design is now "dshell". "vshell" stays accepted on input
# (configs, --start), and run directories written before the rename (history_vshell.csv, xi_vshell_phase*.npy,
# checkpoints/vshell_*.npz, done_vshell.json, start column "vshell") are still read.
START_ALIASES = {"vshell": "dshell"}
LEGACY_START_NAMES = {"dshell": ("vshell",)}


def canonical_start(s: str) -> str:
    """Current name of a start ("vshell" -> "dshell"; others unchanged)."""
    return START_ALIASES.get(s, s)


def start_names(s: str) -> tuple:
    """Canonical name first, then legacy names whose files may exist in older run directories."""
    s = canonical_start(s)
    return (s,) + LEGACY_START_NAMES.get(s, ())


def start_file(run_dir, template: str, start: str) -> str:
    """Path of `template.format(name)` in run_dir for the first name in `start_names(start)` that exists; the
    canonical name's path when none exists (where new files are written)."""
    paths = [os.path.join(run_dir, template.format(n)) for n in start_names(start)]
    return next((q for q in paths if os.path.exists(q)), paths[0])


def normalise_starts(cfg: dict) -> dict:
    """Map aliased start names and the legacy `optimiser.vshell_run` key, in place (also used on config_used.json)."""
    opt = cfg.get("optimiser") or {}
    if "starts" in opt:
        opt["starts"] = list(dict.fromkeys(canonical_start(s) for s in opt["starts"]))
    if opt.get("vshell_run") and not opt.get("dshell_run"):
        opt["dshell_run"] = opt["vshell_run"]
    return cfg


def parse_set(items) -> dict:
    """['objective.w_capacity=0.8', 'grid.phases=[...]'] → nested dict; values parsed as JSON where possible."""
    out: dict = {}
    for it in items or []:
        key, _, val = it.partition("=")
        try:
            v = json.loads(val)
        except json.JSONDecodeError:
            v = val
        d = out
        parts = key.split(".")
        for p in parts[:-1]:
            d = d.setdefault(p, {})
        d[parts[-1]] = v
    return out


def phase_value(entry, phase: int, frac: float = 0.0):
    """Value of a phase-indexed entry for continuation phase `phase` at fraction `frac` ∈ [0, 1] of that phase."""
    if not isinstance(entry, (list, tuple)):
        return entry
    v = entry[min(phase, len(entry) - 1)]
    if isinstance(v, (list, tuple)):
        return v[0] + (v[1] - v[0]) * frac
    return v


def validate(cfg: dict) -> None:
    if not cfg["supports"]:
        raise ValueError("config: at least one 'supports' face selector is required")
    if not cfg["loads"]:
        raise ValueError("config: at least one entry in 'loads' is required")
    for L in cfg["loads"]:
        if "faces" not in L or "force_N" not in L or len(L["force_N"]) != 3:
            raise ValueError("config: each load needs 'faces' (selector) and 'force_N' [fx, fy, fz]")
    o = cfg["objective"]
    if o.get("type", "compliance") not in ("compliance", "weighted", "lightweight"):
        raise ValueError("objective.type must be 'lightweight', 'weighted' or 'compliance'")
    if o.get("type") == "lightweight":
        for k in ("lw_margin_stiffness", "lw_margin_capacity"):
            if k in o:
                raise ValueError(f"objective.{k} was replaced by requirements.margin (docs/lightweighting/PLAN.md)")
        r = cfg.get("requirements") or {}
        if not float(r.get("margin", 0.0)) >= 0:
            raise ValueError("requirements.margin must be >= 0")
        for k in ("c_star_Nmm", "lambda_star"):
            if r.get(k) is not None and not float(r[k]) > 0:
                raise ValueError(f"requirements.{k} must be > 0 or null (relative to the solid)")
        if not cfg["capacity"]["buckling"]:
            raise ValueError("lightweight mode constrains λ1: capacity.buckling must be true")
    if o.get("type") == "weighted" and (o["w_stiffness"] < 0 or o["w_capacity"] < 0
                                        or (o["w_stiffness"] + o["w_capacity"]) == 0):
        raise ValueError("objective weights must be >= 0 and not both zero")
    for k in ("floor_stiffness", "floor_capacity", "floor_strength", "floor_buckling"):
        if o.get(k) is not None and not float(o[k]) > 0:
            raise ValueError(f"objective.{k} must be > 0 (or null for the optional per-mode floors)")
    bad = set(o.get("constraints", [])) - {"buckling", "strength"}
    if bad:
        raise ValueError(f"objective.constraints: unknown {sorted(bad)} (buckling, strength)")
    g = cfg["design"]["closure_gamma"]
    if not 0.6 <= g <= 0.9:
        raise ValueError("design.closure_gamma must lie in [0.6, 0.9] (THEORY §3.8)")
    tm = cfg["design"].get("taper_mm")
    if tm is not None and not (isinstance(tm, (int, float)) and tm >= 0):
        raise ValueError("design.taper_mm must be null (= filter radius) or a length >= 0 mm")
    if cfg["design"].get("uniform_wall", False) and o.get("type") != "lightweight":
        raise ValueError("design.uniform_wall needs objective.type = 'lightweight'")
    for ph in cfg["grid"]["phases"]:
        k = ph["h_e"] / ph["h_g"]
        if abs(k - round(k)) > 1e-9 or round(k) < 1:
            raise ValueError(f"grid phase {ph}: h_e must be an integer multiple of h_g")
    if cfg["optimiser"]["method"] not in ("mma", "lbfgsb"):
        raise ValueError("optimiser.method must be 'mma' or 'lbfgsb'")
    if cfg["fe"]["engine"] not in ("auto", "direct", "sparse", "twogrid"):
        raise ValueError("fe.engine must be 'auto', 'direct' ('sparse') or 'twogrid'")
    if cfg["fe"]["element_type"] != "q1_im":
        print("config: warning: element_type != q1_im is not a production setting (THEORY §4.1)")


def feasibility_log_tol(cfg: dict) -> float:
    """Allowed log shortfall of every floor/constraint at acceptance: objective.feasibility_tol is a relative fraction
    (0.01 = a ratio may be 1 % below its floor), so g = ln(floor/ratio) ≤ −ln(1 − tol)."""
    return float(-math.log1p(-float(cfg["objective"].get("feasibility_tol", 0.01))))


def is_lightweight(cfg: dict) -> bool:
    """objective.type == "lightweight" (PLAN_lightweight: minimise V/V0 s.t. K/K0, P/P0 ≥ margins)."""
    return (cfg.get("objective") or {}).get("type") == "lightweight"


def floors(cfg: dict) -> tuple:
    """(f_K, f_P) of the optimiser's floor constraints: lightweight (1 + m, 1 + m) for c*/c ≥ f_K and λ1/λ* ≥ f_P
    (requirements.margin), else floor_stiffness / floor_capacity (weighted: K/K0 ≥ f_K, P/P0 ≥ f_P)."""
    o = cfg["objective"]
    if is_lightweight(cfg):
        f = 1.0 + float((cfg.get("requirements") or {}).get("margin", 0.02))
        return f, f
    return float(o["floor_stiffness"]), float(o["floor_capacity"])


def requirement_refs(cfg: dict, C0: float, mu1_0: float) -> dict:
    """c* (N·mm) and λ* of the lightweight constraints: absolute values from `requirements`, else relative to the solid
    on the same grid (C0, λ1,0 = 1/μ1,0). Returns {c_star, lam_star, c_star_mode, lam_star_mode}."""
    r = cfg.get("requirements") or {}
    cs, ls = r.get("c_star_Nmm"), r.get("lambda_star")
    lam0 = 1.0 / mu1_0 if mu1_0 and mu1_0 > 0 else float("inf")
    return dict(c_star=float(cs) if cs is not None else float(C0),
                lam_star=float(ls) if ls is not None else float(lam0),
                c_star_mode="absolute" if cs is not None else "relative",
                lam_star_mode="absolute" if ls is not None else "relative")


def solid_mass_check(cfg: dict, solid_g) -> dict | None:
    """Solid mass vs the thesis reference (checks.solid_mass_ref_g[name]) within checks.solid_mass_tol."""
    c = cfg.get("checks") or {}
    ref = (c.get("solid_mass_ref_g") or {}).get(cfg.get("name"))
    if ref is None or solid_g is None:
        return None
    rel = float(solid_g) / float(ref) - 1.0
    tol = float(c.get("solid_mass_tol", 0.01))
    return dict(reference_g=float(ref), solid_g=float(solid_g), rel_error=rel, tol=tol, ok=bool(abs(rel) <= tol))


def void_min_eff(cfg: dict) -> float:
    """Minimum void width (mm) used by the optimiser and the export alike: manufacturing.void_min_mm, raised to
    escape_hole_diameter_mm + hole_clearance_mm when export.escape_holes is on (a hole's inner end must fit)."""
    m = cfg["manufacturing"]
    v = float(m["void_min_mm"])
    if (cfg.get("export") or {}).get("escape_holes", False):
        v = max(v, float(m["escape_hole_diameter_mm"]) + float(m.get("hole_clearance_mm", 0.5)))
    return v


def copy_cfg(cfg: dict) -> dict:
    return copy.deepcopy(cfg)
