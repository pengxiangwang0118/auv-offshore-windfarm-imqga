"""
Rigorous Reconstructed Shallow Offshore Wind Farm Multi-Objective Path Planning Benchmark (v5).
Implements all v5 peer-review corrections:
  1. Analytic divergence-free current field via exact partial derivatives of a Gaussian
     stream-function eddy field psi(x, y) on a 101x101 grid (dx = dy = 10 m), with explicit
     normalization coefficient `scale` exported for full reproducibility.
  2. Exact Shapely continuous-boundary signed Euclidean distance field (401x401, res = 2.5 m),
     eliminating EDT pixel-center positive distance bias.
  3. High-resolution clamped cubic B-spline decoding (N_s = 250) and physically consistent
     discrete curvature constraint kappa_k <= 1 / R_min (R_min = 45.0 m).
  4. Unified decision variable bounds [25.0, 975.0] across initialization, Deb (2002) bounded
     SBX (with defensive entry clipping), bounded Polynomial Mutation (eta_m = 20), and repair.
  5. Upgraded MOPSO (crowding-distance roulette variant) with bounded Polynomial Mutation
     (p_m = 1/D, eta_m = 20, equal strength to NSGA-II) and post-repair velocity damping (0.5x).
  6. Unconfounded, leak-free progressive ablation with unified progress tau = nfes / max_nfes,
     unified exploration annealing sigma_exp = 55.0 * (1.0 - 0.80 * tau), and unified guidance
     step r_step ~ U(0.40, 1.05):
       - QGA-Base : fixed scalar rotation angle (0.030, three-state update), random archive guide
       - IMQGA-v1 : + dimension-wise direction-aware three-state adaptive quantum rotation gate
       - IMQGA-v2 : + crowding-distance binary tournament guidance & fixed stagnation Q-angle damping
       - IMQGA    : + within-budget (last 400 NFEs) directional Pareto-front refinement
  7. Scale-normalized duplicate filtering in external archive update, direct geometric corridor
     classification (South_Corridor_Count), nonparametric Median/IQR + Rank-biserial effect sizes,
     theta-dynamics diagnostics, and reference-front P* contribution audit.
"""

import argparse
import heapq
import json
import time
from pathlib import Path
import numpy as np
import pandas as pd
from scipy.interpolate import BSpline, RegularGridInterpolator
from scipy.stats import wilcoxon, rankdata
from shapely.geometry import Polygon, LineString, Point
from shapely.ops import unary_union
from shapely import affinity, contains_xy, points as shp_points, distance as shp_distance


# ==============================================================================
# 1. Realistic 1000 m x 1000 m Shallow Offshore Wind Farm Environment
# ==============================================================================

def make_irregular_shoal(cx, cy, a, b, angle_deg, rng, n_verts=48):
    theta = np.linspace(0.0, 2.0 * np.pi, n_verts, endpoint=False)
    p2, p3 = rng.uniform(0, 2 * np.pi, size=2)
    mod = 1.0 + 0.09 * np.cos(2 * theta + p2) + 0.06 * np.cos(3 * theta + p3)
    lx = a * mod * np.cos(theta)
    ly = b * mod * np.sin(theta)
    th = np.deg2rad(angle_deg)
    return Polygon(np.column_stack([cx + lx * np.cos(th) - ly * np.sin(th),
                                    cy + lx * np.sin(th) + ly * np.cos(th)]))


def make_monopile(cx, cy, r, n_verts=36):
    theta = np.linspace(0.0, 2.0 * np.pi, n_verts, endpoint=False)
    return Polygon(np.column_stack([cx + r * np.cos(theta), cy + r * np.sin(theta)]))


def make_rotated_rect(cx, cy, w, h, angle_deg):
    hw, hh = 0.5 * w, 0.5 * h
    base = Polygon([(-hw, -hh), (hw, -hh), (hw, hh), (-hw, hh)])
    return affinity.translate(affinity.rotate(base, angle_deg, origin=(0.0, 0.0)), xoff=cx, yoff=cy)


def build_windfarm_environment():
    rng = np.random.default_rng(20261206)
    domain = np.array([0.0, 1000.0, 0.0, 1000.0])
    start = np.array([65.0, 80.0])
    goal = np.array([920.0, 900.0])
    safety_margin = 15.0
    discrete_delta = 3.0  # unified hard clearance = 18.0 m

    turbine_specs = [
        (170.0, 840.0, 18.0), (375.0, 830.0, 19.0), (585.0, 855.0, 17.0), (775.0, 835.0, 18.0),
        (155.0, 610.0, 19.0), (360.0, 605.0, 18.0), (575.0, 620.0, 20.0), (810.0, 600.0, 17.0),
        (185.0, 395.0, 17.0), (355.0, 380.0, 19.0), (735.0, 405.0, 18.0), (875.0, 365.0, 19.0),
        (275.0, 165.0, 18.0), (560.0, 175.0, 19.0), (825.0, 175.0, 17.0),
    ]
    turbines = [make_monopile(cx, cy, r) for cx, cy, r in turbine_specs]

    shoal_specs = [
        (265.0, 725.0, 52.0, 26.0, -20.0), (485.0, 735.0, 48.0, 24.0, 28.0),
        (250.0, 495.0, 50.0, 24.0, -28.0), (465.0, 285.0, 54.0, 27.0, 16.0),
        (685.0, 275.0, 52.0, 25.0, -12.0), (705.0, 715.0, 46.0, 23.0, 34.0),
        (865.0, 495.0, 44.0, 22.0, -35.0),
    ]
    shoals = [make_irregular_shoal(cx, cy, a, b, ang, rng) for cx, cy, a, b, ang in shoal_specs]

    substation_specs = [
        (465.0, 475.0, 82.0, 42.0, 15.0),
        (650.0, 525.0, 68.0, 38.0, -12.0),
    ]
    substations = [make_rotated_rect(cx, cy, w, h, ang) for cx, cy, w, h, ang in substation_specs]

    # Exact analytic divergence-free ocean current field via Gaussian stream-function eddies
    # psi(x, y) = u0*y - v0*x + A_w*sin(k_w*x)*cos(k_w*y)
    #             + sum_{i=1}^3 gamma_i * exp(-((x - x_i)^2 + (y - y_i)^2) / (2*sigma_i^2))
    # where u0 = 0.48, v0 = 0.40, A_w = 28.0, k_w = pi/1000.
    # U = dpsi/dy, V = -dpsi/dx  ==>  dU/dx + dV/dy == 0 identically everywhere.
    x = np.linspace(0.0, 1000.0, 101)
    y = np.linspace(0.0, 1000.0, 101)
    X, Y = np.meshgrid(x, y)

    u0, v0 = 0.48, 0.40
    k_wave = np.pi / 1000.0
    dpsi_dy = u0 - 28.0 * k_wave * np.sin(k_wave * X) * np.sin(k_wave * Y)
    dpsi_dx = -v0 + 28.0 * k_wave * np.cos(k_wave * X) * np.cos(k_wave * Y)

    # Three Gaussian stream-function eddies: (x_i, y_i, gamma_i, sigma_i)
    eddies = [
        (290.0, 690.0, -165.0, 185.0),
        (710.0, 310.0, 165.0, 185.0),
        (510.0, 500.0, -55.0, 155.0),
    ]
    for xc, yc, gamma, sigma in eddies:
        inv_s2 = 1.0 / (sigma ** 2)
        gauss = gamma * np.exp(-0.5 * ((X - xc) ** 2 + (Y - yc) ** 2) * inv_s2)
        dpsi_dy += gauss * (-(Y - yc) * inv_s2)
        dpsi_dx += gauss * (-(X - xc) * inv_s2)

    U, V = dpsi_dy, -dpsi_dx
    scale = 0.98 / float(np.max(np.hypot(U, V)))
    U *= scale
    V *= scale

    return domain, start, goal, safety_margin, discrete_delta, turbines, shoals, substations, X, Y, U, V, scale


# ==============================================================================
# 2. Vectorized B-Spline Basis (N_s=250), Exact-Boundary EDF & 3-Objective Physics
# ==============================================================================

def build_bspline_basis(n_ctrl, n_eval=250, k=3):
    n_knots = n_ctrl + k + 1
    inner = np.linspace(0.0, 1.0, n_knots - 2 * k)
    knots = np.concatenate([np.zeros(k), inner, np.ones(k)])
    t = np.linspace(0.0, 1.0, n_eval)
    B = np.zeros((n_eval, n_ctrl), dtype=float)
    for j in range(n_ctrl):
        c = np.zeros(n_ctrl)
        c[j] = 1.0
        B[:, j] = BSpline(knots, c, k)(t)
    return B


class WindFarmEvaluator:
    def __init__(self, domain, start, goal, safety_margin, discrete_delta, turbines, shoals, substations, X, Y, U, V):
        self.domain = domain
        self.start = start
        self.goal = goal
        self.safety_margin = safety_margin
        self.discrete_delta = discrete_delta
        self.req_clearance = safety_margin + discrete_delta  # 18.0 m unified across ALL algorithms
        self.obs_union = unary_union(turbines + shoals + substations)
        self.safety_union = unary_union([p.buffer(safety_margin, join_style="round") for p in (turbines + shoals + substations)])

        # Unit left-normal (northward) to the start-goal diagonal for geometric corridor classification
        sg_vec = self.goal - self.start
        sg_len = float(np.hypot(sg_vec[0], sg_vec[1]))
        self.sg_normal_north = np.array([-sg_vec[1] / sg_len, sg_vec[0] / sg_len])

        # Exact continuous-boundary signed Euclidean Distance Field on 401x401 grid (res = 2.5 m)
        self.edf_res = 2.5
        gx = np.linspace(0.0, 1000.0, 401)
        gy = np.linspace(0.0, 1000.0, 401)
        GX, GY = np.meshgrid(gx, gy)
        inside = contains_xy(self.obs_union, GX, GY)
        grid_pts = shp_points(GX.ravel(), GY.ravel())
        d_exact = shp_distance(grid_pts, self.obs_union.boundary).reshape(GX.shape)
        self.edf = np.where(inside, -d_exact, d_exact)
        self.edf_gy, self.edf_gx = np.gradient(self.edf, gy, gx)

        self.edf_interp = RegularGridInterpolator((gy, gx), self.edf, bounds_error=False, fill_value=-50.0)
        self.gx_interp = RegularGridInterpolator((gy, gx), self.edf_gx, bounds_error=False, fill_value=0.0)
        self.gy_interp = RegularGridInterpolator((gy, gx), self.edf_gy, bounds_error=False, fill_value=0.0)
        self.u_interp = RegularGridInterpolator((Y[:, 0], X[0, :]), U, bounds_error=False, fill_value=0.0)
        self.v_interp = RegularGridInterpolator((Y[:, 0], X[0, :]), V, bounds_error=False, fill_value=0.0)

        self.n_wp = 8
        self.n_eval = 250  # Dense clamped cubic B-spline sampling
        self.B = build_bspline_basis(self.n_wp + 2, self.n_eval, k=3)
        self.xl = 25.0
        self.xu = 975.0

        self.rho = 1025.0
        self.Cd = 0.30
        self.A = 0.05
        self.v_g = 2.0
        self.v_s_max = 2.8           # Maximum thruster water-relative speed constraint (m/s)
        self.R_min = 45.0            # Minimum turning radius constraint (m)
        self.kappa_max = 1.0 / 45.0  # Discrete curvature upper bound kappa_max = 1/R_min (m^-1)
        self.alpha_risk = 0.045
        self.eval_counter = 0

    def reset_counter(self):
        self.eval_counter = 0

    def decode_batch(self, pop_wp):
        P = pop_wp.shape[0]
        s = np.broadcast_to(self.start, (P, 1, 2))
        g = np.broadcast_to(self.goal, (P, 1, 2))
        return np.einsum("nm,pmd->pnd", self.B, np.concatenate([s, pop_wp, g], axis=1))

    def normal_offset_mean(self, curve):
        """Mean signed normal offset (m) relative to start-goal diagonal (>0 north/favorable, <0 south/adverse)."""
        rel = curve - self.start[None, :]
        return float(np.mean(rel @ self.sg_normal_north))

    def repair_batch(self, pop_wp, n_steps=16):
        """Unified EDF-gradient obstacle repair + mild hairpin smoothing shared by ALL MO algorithms."""
        wp = np.clip(pop_wp.copy(), self.xl, self.xu)
        s = np.broadcast_to(self.start, (wp.shape[0], 1, 2))
        g = np.broadcast_to(self.goal, (wp.shape[0], 1, 2))
        for _ in range(2):
            ctrl = np.concatenate([s, wp, g], axis=1)
            v1 = ctrl[:, 1:-1, :] - ctrl[:, :-2, :]
            v2 = ctrl[:, 2:, :] - ctrl[:, 1:-1, :]
            cos_a = np.sum(v1 * v2, axis=-1) / (np.hypot(v1[..., 0], v1[..., 1]) * np.hypot(v2[..., 0], v2[..., 1]) + 1e-8)
            sharp = cos_a < 0.0
            if np.any(sharp):
                mid = 0.5 * (ctrl[:, :-2, :] + ctrl[:, 2:, :])
                wp = np.where(sharp[..., None], 0.5 * wp + 0.5 * mid, wp)

        target = self.req_clearance + 1.5
        for _ in range(n_steps):
            pts_yx = wp[..., ::-1]
            d = self.edf_interp(pts_yx)
            mask = d < target
            if not np.any(mask):
                break
            gx = self.gx_interp(pts_yx)
            gy = self.gy_interp(pts_yx)
            norm = np.hypot(gx, gy) + 1e-8
            step = np.clip(target - d + 3.0, 2.0, 22.0)
            wp[..., 0] = np.where(mask, wp[..., 0] + step * gx / norm, wp[..., 0])
            wp[..., 1] = np.where(mask, wp[..., 1] + step * gy / norm, wp[..., 1])
            wp = np.clip(wp, self.xl, self.xu)
        return wp

    def evaluate_batch(self, pop_wp):
        self.eval_counter += pop_wp.shape[0]
        curves = self.decode_batch(pop_wp)
        diffs = np.diff(curves, axis=1)
        ds = np.hypot(diffs[..., 0], diffs[..., 1])
        L = np.sum(ds, axis=1)

        mids = 0.5 * (curves[:, :-1, :] + curves[:, 1:, :])
        mids_yx = mids[..., ::-1]
        tangents = diffs / np.maximum(ds[..., None], 1e-9)

        u_c = self.u_interp(mids_yx)
        v_c = self.v_interp(mids_yx)
        vr_mag = np.hypot(self.v_g * tangents[..., 0] - u_c, self.v_g * tangents[..., 1] - v_c)

        dt = ds / self.v_g
        e_drag_kJ = np.sum(0.5 * self.rho * self.Cd * self.A * (vr_mag ** 3) * dt, axis=1) / 1000.0

        d_curve = self.edf_interp(curves[..., ::-1])
        d_mids = 0.5 * (d_curve[:, :-1] + d_curve[:, 1:])

        # Hard constraints: unified clearance >= 18.0 m, domain margin [15, 985] m,
        # thruster water-relative speed <= 2.8 m/s, discrete curvature kappa_k <= 1 / R_min
        viol_obs = np.maximum(0.0, self.req_clearance - d_curve)
        viol_bnd = (
            np.maximum(0.0, 15.0 - curves[..., 0]) + np.maximum(0.0, curves[..., 0] - 985.0)
            + np.maximum(0.0, 15.0 - curves[..., 1]) + np.maximum(0.0, curves[..., 1] - 985.0)
        )
        viol_vel = np.maximum(0.0, vr_mag - self.v_s_max)
        t1, t2 = tangents[:, :-1, :], tangents[:, 1:, :]
        dphi_rad = np.arccos(np.clip(np.sum(t1 * t2, axis=-1), -1.0, 1.0))
        ds_bar = 0.5 * (ds[:, :-1] + ds[:, 1:])
        kappa = dphi_rad / np.maximum(ds_bar, 1e-6)
        viol_curv = np.maximum(0.0, kappa - self.kappa_max)

        cv = (
            np.sum(viol_obs, axis=1)
            + np.sum(viol_bnd, axis=1)
            + 50.0 * np.sum(viol_vel, axis=1)
            + 500.0 * np.sum(viol_curv, axis=1)
        )

        R = np.sum(ds * np.exp(-self.alpha_risk * np.maximum(0.0, d_mids - self.safety_margin)), axis=1) / np.maximum(L, 1e-6)
        return np.column_stack([L, e_drag_kJ, R]), cv

    def evaluate_single_polyline_exact(self, path, is_piecewise_grid=False):
        pts = []
        for i in range(len(path) - 1):
            p0, p1 = path[i], path[i + 1]
            n = max(2, int(np.ceil(np.hypot(p1[0] - p0[0], p1[1] - p0[1]) / 2.0)))
            t = np.linspace(0.0, 1.0, n, endpoint=(i == len(path) - 2))
            pts.append(p0[None, :] + t[:, None] * (p1 - p0)[None, :])
        pts = np.vstack(pts)

        diffs = np.diff(pts, axis=0)
        ds = np.hypot(diffs[:, 0], diffs[:, 1])
        L = float(np.sum(ds))

        mids = 0.5 * (pts[:-1] + pts[1:])
        tangents = diffs / np.maximum(ds[:, None], 1e-9)
        u_c = self.u_interp(mids[:, ::-1])
        v_c = self.v_interp(mids[:, ::-1])
        vr_mag = np.hypot(self.v_g * tangents[:, 0] - u_c, self.v_g * tangents[:, 1] - v_c)
        e_drag_kJ = float(np.sum(0.5 * self.rho * self.Cd * self.A * (vr_mag ** 3) * (ds / self.v_g)) / 1000.0)
        max_vr = float(np.max(vr_mag))

        d_mids = np.array([self.obs_union.distance(Point(p[0], p[1])) for p in mids])
        R = float(np.sum(ds * np.exp(-self.alpha_risk * np.maximum(0.0, d_mids - self.safety_margin))) / L)

        line = LineString(path)
        min_obs = float(line.distance(self.obs_union))
        edf_min_obs = float(np.min(self.edf_interp(path[:, ::-1])))
        buf_gap = float(line.distance(self.safety_union))

        seg_vecs = np.diff(path, axis=0)
        seg_lens = np.hypot(seg_vecs[:, 0], seg_vecs[:, 1])
        valid = seg_lens > 1e-6
        seg_vecs, seg_lens = seg_vecs[valid], seg_lens[valid]
        ds_max = float(np.max(seg_lens)) if len(seg_lens) > 0 else 0.0
        max_turn = 0.0
        max_kappa = 0.0
        for i in range(len(seg_vecs) - 1):
            cos_a = np.dot(seg_vecs[i], seg_vecs[i + 1]) / (seg_lens[i] * seg_lens[i + 1])
            dphi = float(np.arccos(np.clip(cos_a, -1.0, 1.0)))
            max_turn = max(max_turn, float(np.rad2deg(dphi)))
            ds_bar = 0.5 * (seg_lens[i] + seg_lens[i + 1])
            max_kappa = max(max_kappa, dphi / max(ds_bar, 1e-6))

        if is_piecewise_grid:
            max_kappa_out = np.nan
            min_r_out = np.nan
        else:
            max_kappa_out = max_kappa
            min_r_out = (1.0 / max_kappa) if max_kappa > 1e-9 else np.inf

        return {
            "L": L, "T": L / self.v_g, "E_drag_kJ": e_drag_kJ, "R": R,
            "max_vr": max_vr, "max_turn": max_turn,
            "max_kappa": max_kappa_out, "min_turn_radius": min_r_out,
            "min_obs": min_obs, "edf_min_obs": edf_min_obs,
            "edf_bias": edf_min_obs - min_obs,
            "buf_gap": buf_gap, "ds_max": ds_max,
        }


# ==============================================================================
# 3. Vectorized Multi-Objective Utilities (NDS, Crowding, Exact 3D HV, HV_20, IGD)
# ==============================================================================

def constrained_dominates(o1, c1, o2, c2):
    if c1 == 0.0 and c2 > 0.0:
        return True
    if c1 > 0.0 and c2 == 0.0:
        return False
    if c1 > 0.0 and c2 > 0.0:
        return c1 < c2
    return np.all(o1 <= o2) and np.any(o1 < o2)


def fast_nondominated_sort(objs, cv):
    """Vectorized constrained fast non-dominated sort."""
    N = len(objs)
    feas = (cv == 0.0)
    f_p = feas[:, None]
    f_q = feas[None, :]
    cv_dom = (~f_p) & (~f_q) & (cv[:, None] < cv[None, :])
    obj_le = np.all(objs[:, None, :] <= objs[None, :, :], axis=2)
    obj_lt = np.any(objs[:, None, :] < objs[None, :, :], axis=2)
    dom = (f_p & (~f_q)) | cv_dom | (f_p & f_q & obj_le & obj_lt)
    np.fill_diagonal(dom, False)

    n_dom = dom.sum(axis=0).astype(int)
    rank = np.zeros(N, dtype=int)
    fronts = []
    cur = np.where(n_dom == 0)[0]
    r = 0
    while len(cur) > 0:
        fronts.append(cur.tolist())
        rank[cur] = r
        n_dom[cur] = -1
        dec = dom[cur].sum(axis=0)
        n_dom = np.where(n_dom >= 0, n_dom - dec, -1)
        cur = np.where(n_dom == 0)[0]
        r += 1
    return fronts, rank


def crowding_distance(objs, front):
    m = len(front)
    if m == 0:
        return np.array([])
    if m <= 2:
        return np.full(m, np.inf)
    cd = np.zeros(m)
    f_objs = objs[front]
    for k in range(f_objs.shape[1]):
        order = np.argsort(f_objs[:, k])
        cd[order[0]] = np.inf
        cd[order[-1]] = np.inf
        span = f_objs[order[-1], k] - f_objs[order[0], k]
        if span > 1e-12:
            cd[order[1:-1]] += (f_objs[order[2:], k] - f_objs[order[:-2], k]) / span
    return cd


def update_archive(arch_wp, arch_obj, cand_wp, cand_obj, cand_cv, max_size=40, return_keep_idx=False):
    """Vectorized non-dominated archive update with scale-normalized duplicate filtering and crowding truncation."""
    feas = cand_cv == 0.0
    if not np.any(feas):
        if return_keep_idx:
            return arch_wp, arch_obj, np.arange(len(arch_obj), dtype=int)
        return arch_wp, arch_obj
    c_wp, c_obj = cand_wp[feas], cand_obj[feas]
    all_wp = c_wp if len(arch_obj) == 0 else np.concatenate([arch_wp, c_wp], axis=0)
    all_obj = c_obj if len(arch_obj) == 0 else np.concatenate([arch_obj, c_obj], axis=0)
    orig_idx = np.arange(len(all_obj), dtype=int)

    N = len(all_obj)
    if N > 1:
        diff = all_obj[:, None, :] - all_obj[None, :, :]
        le = np.all(diff <= 0.0, axis=2)
        lt = np.any(diff < 0.0, axis=2)
        dom = le & lt  # dom[j, i] means j dominates i
        np.fill_diagonal(dom, False)
        dominated = np.any(dom, axis=0)

        # Scale-normalized duplicate filtering (avoids mixing L~1230 and R~0.16 on a single absolute tolerance)
        span = np.ptp(all_obj, axis=0)
        scale = np.where(span > 1e-12, span, np.maximum(np.abs(all_obj.mean(axis=0)), 1.0))
        norm_diff = np.abs(diff) / scale[None, None, :]
        close = np.all(norm_diff <= 1e-5, axis=2)
        dup_earlier = np.any(np.tril(close, k=-1), axis=1)
        keep = ~(dominated | dup_earlier)
        nd_wp, nd_obj, nd_idx = all_wp[keep], all_obj[keep], orig_idx[keep]
    else:
        nd_wp, nd_obj, nd_idx = all_wp, all_obj, orig_idx

    if len(nd_obj) > max_size:
        cd = crowding_distance(nd_obj, np.arange(len(nd_obj)))
        top = np.argsort(cd)[::-1][:max_size]
        nd_wp, nd_obj, nd_idx = nd_wp[top], nd_obj[top], nd_idx[top]
    if return_keep_idx:
        return nd_wp, nd_obj, nd_idx
    return nd_wp, nd_obj


def truncate_equal_k(objs, k=20):
    if len(objs) <= k:
        return objs
    cd = crowding_distance(objs, np.arange(len(objs)))
    return objs[np.argsort(cd)[::-1][:k]]


def compute_hv_3d(objs, ref_point, norm_min, norm_max):
    if len(objs) == 0:
        return 0.0
    pts = (objs - norm_min) / np.maximum(norm_max - norm_min, 1e-9)
    pts = pts[np.all(pts < ref_point, axis=1)]
    if len(pts) == 0:
        return 0.0
    pts = pts[np.argsort(pts[:, 2])]
    hv = 0.0
    active = []
    for i in range(len(pts)):
        active.append(pts[i, :2])
        z_next = pts[i + 1, 2] if i + 1 < len(pts) else ref_point[2]
        dz = z_next - pts[i, 2]
        if dz <= 0:
            continue
        xy = np.array(active)
        xy = xy[np.argsort(xy[:, 0])]
        pareto_2d = []
        best_y = ref_point[1]
        for xv, yv in xy:
            if yv < best_y:
                pareto_2d.append((xv, yv))
                best_y = yv
        area = sum(((pareto_2d[j + 1][0] if j + 1 < len(pareto_2d) else ref_point[0]) - xv) * (ref_point[1] - yv)
                   for j, (xv, yv) in enumerate(pareto_2d))
        hv += area * dz
    return float(hv)


def compute_igd(objs, ref_front, norm_min, norm_max):
    if len(objs) == 0 or len(ref_front) == 0:
        return np.nan
    p_n = (objs - norm_min) / np.maximum(norm_max - norm_min, 1e-9)
    r_n = (ref_front - norm_min) / np.maximum(norm_max - norm_min, 1e-9)
    dists = np.linalg.norm(r_n[:, None, :] - p_n[None, :, :], axis=-1)
    return float(np.mean(np.min(dists, axis=1)))


def entropy_topsis_select(objs):
    if len(objs) == 1:
        return 0, np.array([1.0])
    mn, mx = objs.min(axis=0), objs.max(axis=0)
    span = np.where(mx - mn > 1e-12, mx - mn, 1.0)
    norm = (mx - objs) / span
    p = (norm + 1e-12) / np.sum(norm + 1e-12, axis=0, keepdims=True)
    e = -(1.0 / np.log(len(objs))) * np.sum(p * np.log(p), axis=0)
    d = np.maximum(1.0 - e, 1e-6)
    w = d / np.sum(d)
    v = norm * w[None, :]
    d_p = np.linalg.norm(v - v.max(axis=0), axis=1)
    d_m = np.linalg.norm(v - v.min(axis=0), axis=1)
    c = d_m / np.maximum(d_p + d_m, 1e-12)
    return int(np.argmax(c)), c


def holm_bonferroni(p_dict):
    """Apply Holm-Bonferroni step-down multiplicity correction to a dict {name: raw_p}."""
    valid_items = [(k, v) for k, v in p_dict.items() if np.isfinite(v)]
    m = len(valid_items)
    if m == 0:
        return {k: np.nan for k in p_dict}
    sorted_items = sorted(valid_items, key=lambda kv: kv[1])
    adj = {}
    running_max = 0.0
    for idx, (k, p_raw) in enumerate(sorted_items):
        p_adj = min(1.0, p_raw * (m - idx))
        running_max = max(running_max, p_adj)
        adj[k] = running_max
    return {k: adj.get(k, np.nan) for k in p_dict}


def rank_biserial_paired(diff):
    """Matched-pairs rank-biserial correlation r = (W+ - W-) / (W+ + W-) in [-1, 1]."""
    nz = diff[np.abs(diff) > 1e-12]
    if len(nz) == 0:
        return 0.0
    ranks = rankdata(np.abs(nz))
    w_pos = float(np.sum(ranks[nz > 0]))
    w_neg = float(np.sum(ranks[nz < 0]))
    return float((w_pos - w_neg) / (w_pos + w_neg))


# ==============================================================================
# 4. Algorithms (Unified Bounds [25, 975], Upgraded MOPSO, Unconfounded Ablation)
# ==============================================================================

def run_astar(ev):
    """Deterministic 8-connected grid A* on 2.5 m exact-boundary EDF grid (18.0 m clearance)."""
    res = ev.edf_res
    ny, nx = ev.edf.shape
    occ = ev.edf.T < ev.req_clearance

    s_idx = (int(round(ev.start[0] / res)), int(round(ev.start[1] / res)))
    g_idx = (int(round(ev.goal[0] / res)), int(round(ev.goal[1] / res)))
    neighbors = [
        (1, 0, 1.0), (-1, 0, 1.0), (0, 1, 1.0), (0, -1, 1.0),
        (1, 1, np.sqrt(2)), (1, -1, np.sqrt(2)), (-1, 1, np.sqrt(2)), (-1, -1, np.sqrt(2)),
    ]
    pq = [(0.0, s_idx)]
    g_score = {s_idx: 0.0}
    parent = {}
    closed = set()
    while pq:
        _, cur = heapq.heappop(pq)
        if cur in closed:
            continue
        if cur == g_idx:
            break
        closed.add(cur)
        cx, cy = cur
        for dx, dy, cost in neighbors:
            nx_i, ny_i = cx + dx, cy + dy
            if 6 <= nx_i < nx - 6 and 6 <= ny_i < ny - 6 and not occ[nx_i, ny_i]:
                nxt = (nx_i, ny_i)
                ng = g_score[cur] + cost
                if ng < g_score.get(nxt, np.inf):
                    g_score[nxt] = ng
                    parent[nxt] = cur
                    heapq.heappush(pq, (ng + np.hypot(g_idx[0] - nx_i, g_idx[1] - ny_i), nxt))

    path = [g_idx]
    cur = g_idx
    while cur in parent:
        cur = parent[cur]
        path.append(cur)
    path.reverse()
    raw = np.array([[p[0] * res, p[1] * res] for p in path], dtype=float)
    raw[0], raw[-1] = ev.start, ev.goal
    kept = [raw[0]]
    for i in range(1, len(raw) - 1):
        v1, v2 = raw[i] - kept[-1], raw[i + 1] - raw[i]
        if abs(v1[0] * v2[1] - v1[1] * v2[0]) > 1e-6:
            kept.append(raw[i])
    kept.append(raw[-1])
    return np.array(kept, dtype=float)


def _init_pop(ev, pop_size, rng):
    """Unified uniform random initialization shared identically by ALL MO algorithms."""
    M = ev.n_wp
    t = np.linspace(0.0, 1.0, M + 2)[1:-1]
    base_x = ev.start[0] + t * (ev.goal[0] - ev.start[0])
    base_y = ev.start[1] + t * (ev.goal[1] - ev.start[1])
    pop = np.zeros((pop_size, M, 2))
    for m in range(M):
        pop[:, m, 0] = np.clip(base_x[m] + rng.uniform(-240.0, 240.0, size=pop_size), ev.xl, ev.xu)
        pop[:, m, 1] = np.clip(base_y[m] + rng.uniform(-240.0, 240.0, size=pop_size), ev.xl, ev.xu)
    return ev.repair_batch(pop)


def run_directional_archive_refine(ev, rng, arch_wp, arch_obj, nfes, max_nfes, hv_hist):
    """Shared within-budget directional Pareto-front refinement (used identically by IMQGA & NSGA-II+Refine)."""
    step_sigma = 14.0
    while nfes < max_nfes and len(arch_wp) > 0:
        knee_i, _ = entropy_topsis_select(arch_obj)
        anchors = [knee_i] + [int(np.argmin(arch_obj[:, k])) for k in range(3)]
        cd = crowding_distance(arch_obj, np.arange(len(arch_obj)))
        anchors.extend(np.argsort(cd)[::-1][:4].tolist())
        anchors = list(dict.fromkeys(anchors))

        batch_n = min(20, max_nfes - nfes)
        cands = np.empty((batch_n, ev.n_wp, 2))
        for b in range(batch_n):
            a_idx = anchors[b % len(anchors)]
            base = arch_wp[a_idx].copy()
            if b % 2 == 0 and len(arch_wp) >= 3:
                b_idx = rng.integers(0, len(arch_wp))
                lam = rng.uniform(0.15, 0.45)
                cands[b] = (1.0 - lam) * base + lam * arch_wp[b_idx] + rng.normal(0.0, step_sigma * 0.6, size=base.shape)
            else:
                cands[b] = base + rng.normal(0.0, step_sigma, size=base.shape)
        cands = ev.repair_batch(cands)
        c_obj, c_cv = ev.evaluate_batch(cands)
        nfes += batch_n
        arch_wp, arch_obj = update_archive(arch_wp, arch_obj, cands, c_obj, c_cv)
        step_sigma = max(2.5, step_sigma * 0.88)
        if nfes % 400 == 0 or nfes >= max_nfes:
            hv_hist.append((nfes, arch_obj.copy()))
    return arch_wp, arch_obj, nfes


def bounded_sbx_crossover(p1, p2, rng, p_c=0.9, eta_c=15.0, xl=25.0, xu=975.0):
    """
    Standard Deb (2002) bounded Simulated Binary Crossover (SBX), vectorized:
      - Defensive clipping to [xl, xu] eliminating any risk of alpha1/alpha2 < 0
      - Pair-level crossover probability p_c
      - Per-variable crossover probability 0.5
      - Bounded alpha/beta_q computation wrt [xl, xu]
      - Per-variable 0.5 child swap preserving building-block recombination
    """
    p1 = np.clip(p1, xl, xu)
    p2 = np.clip(p2, xl, xu)
    n_pairs = p1.shape[0]
    do_pair = rng.random(n_pairs) < p_c
    diff = np.abs(p1 - p2)
    do_var = do_pair[:, None, None] & (rng.random(p1.shape) < 0.5) & (diff > 1e-14)

    c1 = p1.copy()
    c2 = p2.copy()
    if not np.any(do_var):
        return c1, c2

    y1 = np.minimum(p1[do_var], p2[do_var])
    y2 = np.maximum(p1[do_var], p2[do_var])
    dy = y2 - y1
    u = rng.random(y1.shape)
    exp_inv = 1.0 / (eta_c + 1.0)

    # Lower-bounded child
    beta1 = 1.0 + 2.0 * (y1 - xl) / dy
    alpha1 = 2.0 - np.power(beta1, -(eta_c + 1.0))
    betaq1 = np.where(u <= (1.0 / alpha1),
                      np.power(u * alpha1, exp_inv),
                      np.power(1.0 / np.maximum(2.0 - u * alpha1, 1e-15), exp_inv))
    ch1 = np.clip(0.5 * ((y1 + y2) - betaq1 * dy), xl, xu)

    # Upper-bounded child
    beta2 = 1.0 + 2.0 * (xu - y2) / dy
    alpha2 = 2.0 - np.power(beta2, -(eta_c + 1.0))
    betaq2 = np.where(u <= (1.0 / alpha2),
                      np.power(u * alpha2, exp_inv),
                      np.power(1.0 / np.maximum(2.0 - u * alpha2, 1e-15), exp_inv))
    ch2 = np.clip(0.5 * ((y1 + y2) + betaq2 * dy), xl, xu)

    # Per-variable 0.5 child swap (Deb 2002)
    swap = rng.random(y1.shape) < 0.5
    c1[do_var] = np.where(swap, ch2, ch1)
    c2[do_var] = np.where(swap, ch1, ch2)
    return c1, c2


def bounded_polynomial_mutation(offspring, rng, p_m, eta_m=20.0, xl=25.0, xu=975.0):
    """Standard Deb (2002) bounded Polynomial Mutation (vectorized)."""
    x = np.clip(offspring, xl, xu)
    mask = rng.random(x.shape) < p_m
    if not np.any(mask):
        return x
    xm = x[mask]
    span = xu - xl
    delta1 = (xm - xl) / span
    delta2 = (xu - xm) / span
    u = rng.random(xm.shape)
    mut_pow = 1.0 / (eta_m + 1.0)
    val1 = 2.0 * u + (1.0 - 2.0 * u) * ((1.0 - delta1) ** (eta_m + 1.0))
    val2 = 2.0 * (1.0 - u) + 2.0 * (u - 0.5) * ((1.0 - delta2) ** (eta_m + 1.0))
    deltaq = np.where(u <= 0.5, (val1 ** mut_pow) - 1.0, 1.0 - (val2 ** mut_pow))
    x[mask] = np.clip(xm + deltaq * span, xl, xu)
    return x


def run_nsga2(ev, seed, max_nfes=4000, pop_size=40, use_local_refine=False):
    """Vectorized canonical NSGA-II (Deb 2002 bounded SBX eta_c=15 + bounded PM eta_m=20 on [25, 975])
    with optional identical within-budget 400-NFE directional archive refinement (NSGA-II+Refine)."""
    rng = np.random.default_rng(seed)
    refine_budget = 400 if use_local_refine else 0
    evo_budget = max_nfes - refine_budget

    pop = _init_pop(ev, pop_size, rng)
    objs, cv = ev.evaluate_batch(pop)
    nfes = pop_size
    arch_wp, arch_obj = update_archive(np.empty((0, ev.n_wp, 2)), np.empty((0, 3)), pop, objs, cv)
    hv_hist = [(nfes, arch_obj.copy())]
    p_m = 1.0 / (2.0 * ev.n_wp)

    while nfes < evo_budget:
        fronts, rank = fast_nondominated_sort(objs, cv)
        cd = np.zeros(pop_size)
        for f in fronts:
            cd[f] = crowding_distance(objs, f)

        a = rng.integers(0, pop_size, size=pop_size)
        b = rng.integers(0, pop_size, size=pop_size)
        a_better = (rank[a] < rank[b]) | ((rank[a] == rank[b]) & (cd[a] > cd[b]))
        sel = np.where(a_better, a, b)

        p1 = pop[sel[0::2]]
        p2 = pop[sel[1::2]]
        c1, c2 = bounded_sbx_crossover(p1, p2, rng, p_c=0.9, eta_c=15.0, xl=ev.xl, xu=ev.xu)
        offspring = np.empty_like(pop)
        offspring[0::2] = c1
        offspring[1::2] = c2

        offspring = bounded_polynomial_mutation(offspring, rng, p_m=p_m, eta_m=20.0, xl=ev.xl, xu=ev.xu)
        offspring = ev.repair_batch(offspring)

        batch_n = min(pop_size, evo_budget - nfes)
        o_obj, o_cv = ev.evaluate_batch(offspring[:batch_n])
        nfes += batch_n
        arch_wp, arch_obj = update_archive(arch_wp, arch_obj, offspring[:batch_n], o_obj, o_cv)

        comb_pop = np.concatenate([pop, offspring[:batch_n]], axis=0)
        comb_obj = np.concatenate([objs, o_obj], axis=0)
        comb_cv = np.concatenate([cv, o_cv], axis=0)
        c_fronts, _ = fast_nondominated_sort(comb_obj, comb_cv)
        new_idx = []
        for f in c_fronts:
            if len(new_idx) + len(f) <= pop_size:
                new_idx.extend(f)
            else:
                f_cd = crowding_distance(comb_obj, f)
                top = np.argsort(f_cd)[::-1][:pop_size - len(new_idx)]
                new_idx.extend([f[k] for k in top])
                break
        pop, objs, cv = comb_pop[new_idx], comb_obj[new_idx], comb_cv[new_idx]

        if nfes % 400 == 0 or nfes >= evo_budget:
            hv_hist.append((nfes, arch_obj.copy()))

    if use_local_refine and nfes < max_nfes:
        arch_wp, arch_obj, nfes = run_directional_archive_refine(ev, rng, arch_wp, arch_obj, nfes, max_nfes, hv_hist)

    return arch_wp, arch_obj, hv_hist, None


def run_mopso(ev, seed, max_nfes=4000, pop_size=40):
    """Upgraded Crowding-roulette MOPSO with adaptive velocity clamping (65.0 -> 35.75 m/iter),
    bounded Polynomial Mutation (eta_m=20, p_m=1/D matching NSGA-II), and post-repair 0.5x velocity damping."""
    rng = np.random.default_rng(seed)
    pos = _init_pop(ev, pop_size, rng)
    vel = rng.uniform(-25.0, 25.0, size=pos.shape)
    objs, cv = ev.evaluate_batch(pos)
    nfes = pop_size
    p_m = 1.0 / (2.0 * ev.n_wp)

    pbest_pos, pbest_obj, pbest_cv = pos.copy(), objs.copy(), cv.copy()
    arch_wp, arch_obj = update_archive(np.empty((0, ev.n_wp, 2)), np.empty((0, 3)), pos, objs, cv)
    hv_hist = [(nfes, arch_obj.copy())]

    while nfes < max_nfes:
        tau = nfes / max_nfes
        w = 0.72 - 0.34 * tau
        v_max = 65.0 * (1.0 - 0.45 * tau)

        if len(arch_wp) > 0:
            cd = crowding_distance(arch_obj, np.arange(len(arch_obj)))
            cd_fin = np.where(np.isfinite(cd), cd, np.max(cd[np.isfinite(cd)]) * 2.0 if np.any(np.isfinite(cd)) else 1.0)
            probs = (cd_fin + 1e-6) / np.sum(cd_fin + 1e-6)
            gbest = arch_wp[rng.choice(len(arch_wp), size=pop_size, p=probs)]
        else:
            top3 = np.argsort(cv)[:3]
            gbest = pos[rng.choice(top3, size=pop_size)]

        r1, r2 = rng.random(pos.shape), rng.random(pos.shape)
        vel = w * vel + 1.45 * r1 * (pbest_pos - pos) + 1.45 * r2 * (gbest - pos)
        vel = np.clip(vel, -v_max, v_max)
        pos = pos + vel

        # Equal-strength bounded Polynomial Mutation matching NSGA-II (avoids structural baseline weakening)
        pos = bounded_polynomial_mutation(pos, rng, p_m=p_m, eta_m=20.0, xl=ev.xl, xu=ev.xu)

        pos_before = pos.copy()
        pos = ev.repair_batch(pos)
        repaired_wp = np.hypot(pos[..., 0] - pos_before[..., 0], pos[..., 1] - pos_before[..., 1]) > 1e-6
        if np.any(repaired_wp):
            vel[repaired_wp] *= 0.5

        batch_n = min(pop_size, max_nfes - nfes)
        objs_new, cv_new = ev.evaluate_batch(pos[:batch_n])
        nfes += batch_n
        arch_wp, arch_obj = update_archive(arch_wp, arch_obj, pos[:batch_n], objs_new, cv_new)

        for i in range(batch_n):
            if constrained_dominates(objs_new[i], cv_new[i], pbest_obj[i], pbest_cv[i]):
                pbest_pos[i], pbest_obj[i], pbest_cv[i] = pos[i], objs_new[i], cv_new[i]
            elif (cv_new[i] == 0.0 and pbest_cv[i] == 0.0
                  and not constrained_dominates(pbest_obj[i], pbest_cv[i], objs_new[i], cv_new[i])
                  and rng.random() < 0.5):
                pbest_pos[i], pbest_obj[i], pbest_cv[i] = pos[i], objs_new[i], cv_new[i]

        if nfes % 400 == 0 or nfes >= max_nfes:
            hv_hist.append((nfes, arch_obj.copy()))

    return arch_wp, arch_obj, hv_hist, None


def run_imqga_variant(ev, seed, max_nfes=4000, pop_size=40,
                      use_adaptive_qgate=True, use_qnot_crowding=True, use_local_refine=True):
    """
    Unconfounded, leak-free progressive ablation hierarchy.
    ALL quantum variants share identical base skeleton:
      - tau = nfes / max_nfes
      - sigma_exp = 55.0 * (1.0 - 0.80 * tau)
      - r_step ~ U(0.40, 1.05)
      - Three-state constrained dominance update (eliminating non-dominated negative drift)
    Progressive modules:
      - QGA-Base : fixed scalar rotation angle (0.030), random archive guide
      - IMQGA-v1 : + dimension-wise direction-aware three-state adaptive quantum rotation gate
      - IMQGA-v2 : + crowding-distance binary tournament guidance & fixed stagnation Q-angle damping
      - IMQGA    : + within-budget directional Pareto-front refinement (last 400 NFEs: 3600 -> 4000)
    """
    rng = np.random.default_rng(seed)
    refine_budget = 400 if use_local_refine else 0
    evo_budget = max_nfes - refine_budget

    pop = _init_pop(ev, pop_size, rng)
    theta = np.full(pop.shape, np.pi / 4.0)
    stagnation = np.zeros(pop_size, dtype=int)
    objs, cv = ev.evaluate_batch(pop)
    nfes = pop_size

    arch_wp, arch_obj = update_archive(np.empty((0, ev.n_wp, 2)), np.empty((0, 3)), pop, objs, cv)
    hv_hist = [(nfes, arch_obj.copy())]
    theta_diag = {}

    while nfes < evo_budget:
        tau = nfes / max_nfes
        if len(arch_wp) > 0:
            if use_qnot_crowding:
                cd = crowding_distance(arch_obj, np.arange(len(arch_obj)))
                if len(arch_wp) >= 2:
                    idx1 = rng.integers(0, len(arch_wp), size=pop_size)
                    idx2 = rng.integers(0, len(arch_wp), size=pop_size)
                    fin = np.isfinite(cd)
                    cap = np.max(cd[fin]) * 1.2 if np.any(fin) else 1.0
                    cd_c = np.where(fin, cd, cap)
                    sel_idx = np.where(cd_c[idx1] >= cd_c[idx2], idx1, idx2)
                    guide = arch_wp[sel_idx]
                else:
                    guide = arch_wp[np.zeros(pop_size, dtype=int)]
            else:
                guide = arch_wp[rng.integers(0, len(arch_wp), size=pop_size)]
        else:
            top3 = np.argsort(cv)[:3]
            guide = pop[rng.choice(top3, size=pop_size)]

        # Pre-observation stagnation-triggered quantum-angle damping recovery (fixed: reset only if >=1 dim triggered)
        if use_qnot_crowding:
            stalled = stagnation >= 5
            if np.any(stalled):
                p_not = 0.08 * (1.0 - 0.5 * tau)
                not_mask = stalled[:, None, None] & (rng.random(pop.shape) < p_not)
                triggered = np.any(not_mask, axis=(1, 2))
                if np.any(triggered):
                    theta = np.where(not_mask, 0.5 * theta + 0.5 * (np.pi / 4.0), theta)
                    stagnation[triggered] = 0

        # Measurement (exploitation) probability a_j = sin^2(theta_j)
        prob_exploit = np.sin(theta) ** 2
        r_step = rng.uniform(0.40, 1.05, size=pop.shape)
        # Unified Gaussian exploration annealing across ALL quantum variants (eliminates factor confounding)
        sigma_exp = 55.0 * (1.0 - 0.80 * tau)
        child = pop + prob_exploit * (guide - pop) * r_step + rng.normal(0.0, sigma_exp, size=pop.shape) * (1.0 - prob_exploit)

        child = ev.repair_batch(child)
        batch_n = min(pop_size, evo_budget - nfes)
        c_obj, c_cv = ev.evaluate_batch(child[:batch_n])
        nfes += batch_n
        arch_wp, arch_obj = update_archive(arch_wp, arch_obj, child[:batch_n], c_obj, c_cv)

        d_theta = (0.070 * (1.0 - 0.45 * tau)) if use_adaptive_qgate else 0.030
        for i in range(batch_n):
            c_dom_p = constrained_dominates(c_obj[i], c_cv[i], objs[i], cv[i])
            p_dom_c = constrained_dominates(objs[i], cv[i], c_obj[i], c_cv[i])
            if use_adaptive_qgate:
                # Strict three-state dimension-wise direction-aware quantum rotation gate
                aligned = ((child[i] - pop[i]) * (guide[i] - pop[i])) > 0.0
                if c_dom_p:
                    # State 1: offspring strictly constrained-dominates parent
                    step_mat = np.where(aligned, d_theta, -0.5 * d_theta)
                elif p_dom_c:
                    # State 2: parent strictly constrained-dominates offspring
                    step_mat = np.where(aligned, -0.30 * d_theta, 0.25 * d_theta)
                else:
                    # State 3: mutually non-dominated (Pareto same-front progress) -> mild positive reinforcement along aligned dims
                    step_mat = np.where(aligned, 0.35 * d_theta, 0.0)
                theta[i] = np.clip(theta[i] + step_mat, 0.08, np.pi / 2.0 - 0.08)
            else:
                # Three-state fixed-step scalar rotation for QGA-Base (isolates dimension-wise adaptive gate cleanly)
                if c_dom_p:
                    delta_s = d_theta
                elif p_dom_c:
                    delta_s = -0.30 * d_theta
                else:
                    delta_s = 0.0
                theta[i] = np.clip(theta[i] + delta_s, 0.08, np.pi / 2.0 - 0.08)

            if c_dom_p:
                pop[i], objs[i], cv[i] = child[i], c_obj[i], c_cv[i]
                stagnation[i] = 0
            elif (not p_dom_c and c_cv[i] == 0.0 and cv[i] == 0.0 and rng.random() < 0.30):
                pop[i], objs[i], cv[i] = child[i], c_obj[i], c_cv[i]
                stagnation[i] = 0
            else:
                stagnation[i] += 1

        if nfes == 400:
            theta_diag["early"] = (float(np.mean(theta)), float(np.mean(np.sin(theta) ** 2)))
        elif nfes == 2000:
            theta_diag["mid"] = (float(np.mean(theta)), float(np.mean(np.sin(theta) ** 2)))
        if nfes >= evo_budget:
            theta_diag["late"] = (float(np.mean(theta)), float(np.mean(np.sin(theta) ** 2)))

        if nfes % 400 == 0 or nfes >= evo_budget:
            hv_hist.append((nfes, arch_obj.copy()))

    if use_local_refine and nfes < max_nfes:
        arch_wp, arch_obj, nfes = run_directional_archive_refine(ev, rng, arch_wp, arch_obj, nfes, max_nfes, hv_hist)

    return arch_wp, arch_obj, hv_hist, theta_diag


# ==============================================================================
# 5. Main Benchmark Execution (Paired Seeds, Full Verification & Data Export)
# ==============================================================================

def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--n_runs", type=int, default=30, help="Number of paired seeds (default: 30)")
    parser.add_argument("--max_nfes", type=int, default=4000, help="Evaluation budget per run")
    parser.add_argument("--no_save", action="store_true", help="Run diagnostic check without writing output files")
    args = parser.parse_args()

    t0 = time.time()
    domain, start, goal, safety_margin, discrete_delta, turbines, shoals, substations, X, Y, U, V, current_scale = build_windfarm_environment()
    ev = WindFarmEvaluator(domain, start, goal, safety_margin, discrete_delta, turbines, shoals, substations, X, Y, U, V)

    speed_grid = np.hypot(U, V)
    print(f"=== Analytic Divergence-Free Current Field (Gaussian Stream-Function Eddies): |v_c| in [{speed_grid.min():.5f}, {speed_grid.max():.5f}] m/s | scale={current_scale:.6f} ===")
    print(f"=== Exact-Boundary EDF (401x401, res=2.5 m) | Unified Clearance = {ev.req_clearance:.1f} m | N_s = {ev.n_eval} | R_min = {ev.R_min:.1f} m | Bounds = [{ev.xl:.0f}, {ev.xu:.0f}] m ===")

    path_astar = run_astar(ev)
    m_astar = ev.evaluate_single_polyline_exact(path_astar, is_piecewise_grid=True)
    print(
        f"  A* (2.5m Exact EDF): L={m_astar['L']:.2f} m | E_drag={m_astar['E_drag_kJ']:.2f} kJ | "
        f"R={m_astar['R']:.4f} | max_vr={m_astar['max_vr']:.2f} m/s | min_obs={m_astar['min_obs']:.2f} m (EDF={m_astar['edf_min_obs']:.2f} m)"
    )

    n_runs = args.n_runs
    max_nfes = args.max_nfes
    seeds = list(range(1000, 1000 + n_runs))

    algo_specs = [
        ("NSGA-II", lambda s: run_nsga2(ev, s, max_nfes=max_nfes, use_local_refine=False)),
        ("NSGA-II+Refine", lambda s: run_nsga2(ev, s, max_nfes=max_nfes, use_local_refine=True)),
        ("MOPSO", lambda s: run_mopso(ev, s, max_nfes=max_nfes)),
        ("QGA-Base", lambda s: run_imqga_variant(ev, s, max_nfes=max_nfes, use_adaptive_qgate=False, use_qnot_crowding=False, use_local_refine=False)),
        ("IMQGA-v1", lambda s: run_imqga_variant(ev, s, max_nfes=max_nfes, use_adaptive_qgate=True, use_qnot_crowding=False, use_local_refine=False)),
        ("IMQGA-v2", lambda s: run_imqga_variant(ev, s, max_nfes=max_nfes, use_adaptive_qgate=True, use_qnot_crowding=True, use_local_refine=False)),
        ("IMQGA", lambda s: run_imqga_variant(ev, s, max_nfes=max_nfes, use_adaptive_qgate=True, use_qnot_crowding=True, use_local_refine=True)),
    ]

    all_results = {name: [] for name, _ in algo_specs}
    all_pareto_pool = []
    all_pareto_src = []
    algo_timings = {}
    theta_diags = {name: [] for name, _ in algo_specs}

    for name, fn in algo_specs:
        ta = time.time()
        for s in seeds:
            ev.reset_counter()
            arch_wp, arch_obj, hv_hist, t_diag = fn(s)
            assert ev.eval_counter == max_nfes, f"Budget mismatch for {name} seed {s}: {ev.eval_counter} != {max_nfes}"
            all_results[name].append((s, arch_wp, arch_obj, hv_hist))
            if t_diag is not None:
                theta_diags[name].append(t_diag)
            if len(arch_obj) > 0:
                all_pareto_pool.append(arch_obj)
                all_pareto_src.extend([name] * len(arch_obj))
        dt_algo = time.time() - ta
        algo_timings[name] = dt_algo / n_runs
        print(f"  Completed {name:<15s} ({n_runs} runs x {max_nfes} NFEs, verified) in {dt_algo:.2f} s ({dt_algo/n_runs:.3f} s/run)")

    # Print theta-dynamics diagnostic summary for all quantum variants
    print("\n=== QUANTUM ANGLE (theta) & EXPLOITATION PROBABILITY (a_j = sin^2 theta) DIAGNOSTICS ===")
    theta_summary = {}
    for name in ["QGA-Base", "IMQGA-v1", "IMQGA-v2", "IMQGA"]:
        ds = theta_diags[name]
        if ds:
            e_th = float(np.mean([d["early"][0] for d in ds]))
            e_a = float(np.mean([d["early"][1] for d in ds]))
            m_th = float(np.mean([d["mid"][0] for d in ds]))
            m_a = float(np.mean([d["mid"][1] for d in ds]))
            l_th = float(np.mean([d["late"][0] for d in ds]))
            l_a = float(np.mean([d["late"][1] for d in ds]))
            theta_summary[name] = {
                "early_theta": round(e_th, 4), "early_a": round(e_a, 4),
                "mid_theta": round(m_th, 4), "mid_a": round(m_a, 4),
                "late_theta": round(l_th, 4), "late_a": round(l_a, 4),
            }
            print(f"  {name:<10s} | Early(400): theta={e_th:.4f} rad, a={e_a:.4f} | Mid(2000): theta={m_th:.4f} rad, a={m_a:.4f} | Late(end): theta={l_th:.4f} rad, a={l_a:.4f}")

    pool_obj = np.vstack(all_pareto_pool)
    pool_src = np.array(all_pareto_src)
    norm_min = pool_obj.min(axis=0)
    norm_max_98 = np.percentile(pool_obj, 98, axis=0)
    norm_max_100 = pool_obj.max(axis=0)
    ref_pt = np.array([1.1, 1.1, 1.1])

    _, ref_front, ref_keep_idx = update_archive(
        np.empty((0, 1, 2)), np.empty((0, 3)),
        np.zeros((len(pool_obj), 1, 2)), pool_obj, np.zeros(len(pool_obj)), max_size=200,
        return_keep_idx=True
    )
    ref_src = pool_src[ref_keep_idx]
    ref_contrib = {}
    print(f"\n=== REFERENCE FRONT P* COMPOSITION (N = {len(ref_front)}) ===")
    for name, _ in algo_specs:
        cnt = int(np.sum(ref_src == name))
        pct = 100.0 * cnt / max(len(ref_front), 1)
        ref_contrib[name] = {"count": cnt, "pct": round(pct, 2)}
        print(f"  {name:<15s}: {cnt:3d} / {len(ref_front)} ({pct:5.2f}%)")

    raw_rows = []
    hv_curves = {}
    rep_paths = {"A*": path_astar}
    rep_fronts = {}
    rep_seeds = {"A*": None}
    nfe_grid = np.arange(400, max_nfes + 1, 400)

    for name, _ in algo_specs:
        hv_mat = np.zeros((n_runs, len(nfe_grid)))
        run_entries = []
        for r_idx, (s, arch_wp, arch_obj, hv_hist) in enumerate(all_results[name]):
            feas = len(arch_obj) > 0
            hv_val = compute_hv_3d(arch_obj, ref_pt, norm_min, norm_max_98) if feas else 0.0
            hv_100 = compute_hv_3d(arch_obj, ref_pt, norm_min, norm_max_100) if feas else 0.0
            hv20_val = compute_hv_3d(truncate_equal_k(arch_obj, 20), ref_pt, norm_min, norm_max_98) if feas else 0.0
            igd_val = compute_igd(arch_obj, ref_front, norm_min, norm_max_98) if feas else np.nan
            igd_100 = compute_igd(arch_obj, ref_front, norm_min, norm_max_100) if feas else np.nan

            hist_dict = {nfe: compute_hv_3d(ao, ref_pt, norm_min, norm_max_98) for nfe, ao in hv_hist}
            avail_nfes = sorted(hist_dict.keys())
            for k_idx, target_nfe in enumerate(nfe_grid):
                cand = [n for n in avail_nfes if n <= target_nfe]
                hv_mat[r_idx, k_idx] = hist_dict[cand[-1]] if cand else 0.0

            if feas:
                knee_i, _ = entropy_topsis_select(arch_obj)
                best_obj, best_wp = arch_obj[knee_i], arch_wp[knee_i]
                knee_curve = ev.decode_batch(best_wp[None, :, :])[0]
                norm_off = ev.normal_offset_mean(knee_curve)
                south_corridor = int(norm_off < 0.0)
            else:
                best_obj, best_wp = np.array([np.nan, np.nan, np.nan]), None
                norm_off = np.nan
                south_corridor = 0

            raw_rows.append({
                "Algorithm": name, "Seed": s, "Feasible": int(feas), "Archive_Size": len(arch_obj),
                "HV": hv_val, "HV_100": hv_100, "HV_20": hv20_val, "IGD": igd_val, "IGD_100": igd_100,
                "Length_m": float(best_obj[0]), "E_drag_kJ": float(best_obj[1]), "Risk_R": float(best_obj[2]),
                "Normal_Offset_m": round(norm_off, 2) if np.isfinite(norm_off) else np.nan,
                "South_Corridor": south_corridor,
            })
            run_entries.append((hv_val, best_wp, arch_obj, s))

        hv_curves[name] = hv_mat
        feas_entries = [e for e in run_entries if e[1] is not None]
        med_hv = float(np.median([e[0] for e in feas_entries]))
        rep = min(feas_entries, key=lambda e: abs(e[0] - med_hv))
        rep_paths[name] = ev.decode_batch(rep[1][None, :, :])[0]
        rep_fronts[name] = rep[2]
        rep_seeds[name] = rep[3]

    # Verify zero annealing-progress leakage before NFE=3600
    pre_mask = nfe_grid <= 3600
    diff_imqga_v2 = float(np.max(np.abs(hv_curves["IMQGA"][:, pre_mask] - hv_curves["IMQGA-v2"][:, pre_mask])))
    diff_nsga2_ref = float(np.max(np.abs(hv_curves["NSGA-II+Refine"][:, pre_mask] - hv_curves["NSGA-II"][:, pre_mask])))
    print(f"\n=== ZERO-LEAKAGE CHECK (NFE <= 3600) ===")
    print(f"  max |HV(IMQGA) - HV(IMQGA-v2)|         = {diff_imqga_v2:.6f}")
    print(f"  max |HV(NSGA-II+Refine) - HV(NSGA-II)| = {diff_nsga2_ref:.6f}")
    assert diff_imqga_v2 == 0.0, f"Leakage detected between IMQGA and IMQGA-v2: {diff_imqga_v2}"
    assert diff_nsga2_ref == 0.0, f"Leakage detected between NSGA-II+Refine and NSGA-II: {diff_nsga2_ref}"

    df_raw = pd.DataFrame(raw_rows)

    def paired_wilcoxon_and_rb(col, name_a, name_b):
        sub_a = df_raw[df_raw["Algorithm"] == name_a].sort_values("Seed")
        sub_b = df_raw[df_raw["Algorithm"] == name_b].sort_values("Seed")
        x = sub_a[col].values
        y = sub_b[col].values
        mask = np.isfinite(x) & np.isfinite(y)
        diff = x[mask] - y[mask]
        if len(diff) == 0 or np.all(np.abs(diff) < 1e-12):
            return 1.0, 0.0
        pval = float(wilcoxon(diff, alternative="two-sided").pvalue)
        rb = rank_biserial_paired(diff)
        return pval, rb

    main_baselines = ["NSGA-II", "NSGA-II+Refine", "MOPSO"]
    ablation_baselines = ["QGA-Base", "IMQGA-v1", "IMQGA-v2"]

    stat_cols = ["HV", "HV_20", "IGD", "HV_100", "E_drag_kJ", "Risk_R"]
    p_raw = {m: {} for m in stat_cols}
    p_holm = {m: {} for m in stat_cols}
    rb_eff = {m: {} for m in ["HV", "IGD"]}
    for col in stat_cols:
        for fam in [main_baselines, ablation_baselines]:
            raw_fam = {}
            for nm in fam:
                pv, rb = paired_wilcoxon_and_rb(col, "IMQGA", nm)
                raw_fam[nm] = pv
                if col in rb_eff:
                    rb_eff[col][nm] = rb
            adj_fam = holm_bonferroni(raw_fam)
            p_raw[col].update(raw_fam)
            p_holm[col].update(adj_fam)

    # Stepwise pairwise Wilcoxon audit (transparent reporting of every ablation & baseline transition)
    pairwise_specs = [
        ("IMQGA-v1", "QGA-Base"),
        ("IMQGA-v2", "IMQGA-v1"),
        ("IMQGA", "IMQGA-v2"),
        ("IMQGA", "IMQGA-v1"),
        ("IMQGA", "QGA-Base"),
        ("NSGA-II+Refine", "NSGA-II"),
        ("IMQGA", "NSGA-II"),
        ("IMQGA", "NSGA-II+Refine"),
        ("IMQGA", "MOPSO"),
        ("IMQGA-v2", "NSGA-II+Refine"),
    ]
    pairwise_rows = []
    for na, nb in pairwise_specs:
        row_pw = {"Algo_A": na, "Algo_B": nb}
        for col in ["HV", "HV_20", "IGD", "HV_100", "Length_m", "E_drag_kJ", "Risk_R"]:
            ma = df_raw.loc[df_raw["Algorithm"] == na, col].mean()
            mb = df_raw.loc[df_raw["Algorithm"] == nb, col].mean()
            pv, rb = paired_wilcoxon_and_rb(col, na, nb)
            row_pw[f"diff_{col}"] = round(float(ma - mb), 4)
            row_pw[f"p_{col}"] = float(f"{pv:.3e}")
            if col in ("HV", "IGD"):
                row_pw[f"r_{col}"] = round(float(rb), 4)
        pairwise_rows.append(row_pw)
    df_pairwise = pd.DataFrame(pairwise_rows)

    summary_rows = []
    for name, _ in algo_specs:
        sub = df_raw[df_raw["Algorithm"] == name]
        hv_q25, hv_q75 = np.percentile(sub["HV"], [25, 75])
        igd_q25, igd_q75 = np.percentile(sub["IGD"].dropna(), [25, 75])
        row = {
            "Algorithm": name,
            "Feasible_Rate_%": round(100.0 * sub["Feasible"].mean(), 1),
            "Arch_Mean": round(sub["Archive_Size"].mean(), 1),
            "HV_Mean": round(sub["HV"].mean(), 4),
            "HV_Std": round(sub["HV"].std(ddof=1), 4),
            "HV_Median": round(float(sub["HV"].median()), 4),
            "HV_IQR": round(float(hv_q75 - hv_q25), 4),
            "HV_Min": round(float(sub["HV"].min()), 4),
            "HV100_Mean": round(sub["HV_100"].mean(), 4),
            "HV20_Mean": round(sub["HV_20"].mean(), 4),
            "HV20_Std": round(sub["HV_20"].std(ddof=1), 4),
            "IGD_Mean": round(sub["IGD"].mean(), 4),
            "IGD_Std": round(sub["IGD"].std(ddof=1), 4),
            "IGD_Median": round(float(sub["IGD"].median()), 4),
            "IGD_IQR": round(float(igd_q75 - igd_q25), 4),
            "IGD100_Mean": round(sub["IGD_100"].mean(), 4),
            "Length_Mean_m": round(sub["Length_m"].mean(), 2),
            "Length_Std_m": round(sub["Length_m"].std(ddof=1), 2),
            "E_drag_Mean_kJ": round(sub["E_drag_kJ"].mean(), 2),
            "E_drag_Std_kJ": round(sub["E_drag_kJ"].std(ddof=1), 2),
            "Risk_Mean": round(sub["Risk_R"].mean(), 4),
            "Risk_Std": round(sub["Risk_R"].std(ddof=1), 4),
            "Trap_Count_HVlt05": int((sub["HV"] < 0.50).sum()),
            "Trap_Count_HV20lt05": int((sub["HV_20"] < 0.50).sum()),
            "South_Corridor_Count": int(sub["South_Corridor"].sum()),
            "Avg_Time_s": round(algo_timings[name], 3),
        }
        if name != "IMQGA":
            row["p_HV_raw"] = float(f"{p_raw['HV'][name]:.3e}")
            row["p_HV20_raw"] = float(f"{p_raw['HV_20'][name]:.3e}")
            row["p_IGD_raw"] = float(f"{p_raw['IGD'][name]:.3e}")
            row["p_HV"] = float(f"{p_holm['HV'][name]:.3e}")
            row["p_HV20"] = float(f"{p_holm['HV_20'][name]:.3e}")
            row["p_IGD"] = float(f"{p_holm['IGD'][name]:.3e}")
            row["p_HV100"] = float(f"{p_holm['HV_100'][name]:.3e}")
            row["p_E_drag_kJ"] = float(f"{p_holm['E_drag_kJ'][name]:.3e}")
            row["p_Risk_R"] = float(f"{p_holm['Risk_R'][name]:.3e}")
            row["r_HV"] = round(float(rb_eff["HV"][name]), 4)
            row["r_IGD"] = round(float(rb_eff["IGD"][name]), 4)
        else:
            row["p_HV_raw"] = row["p_HV20_raw"] = row["p_IGD_raw"] = np.nan
            row["p_HV"] = row["p_HV20"] = row["p_IGD"] = row["p_HV100"] = np.nan
            row["p_E_drag_kJ"] = row["p_Risk_R"] = np.nan
            row["r_HV"] = row["r_IGD"] = np.nan
        summary_rows.append(row)

    df_summary = pd.DataFrame(summary_rows)
    print(f"\n=== v5 {n_runs}-RUN STATISTICAL SUMMARY (MaxNFEs = {max_nfes}, N_s = {ev.n_eval}, R_min = {ev.R_min} m) ===")
    cols_show = [
        "Algorithm", "Arch_Mean", "HV_Mean", "HV_Std", "HV_Median", "HV_IQR", "HV20_Mean",
        "IGD_Mean", "IGD_Median", "E_drag_Mean_kJ", "Risk_Mean",
        "Trap_Count_HVlt05", "South_Corridor_Count", "p_HV", "p_IGD", "r_HV", "r_IGD"
    ]
    print(df_summary[cols_show].to_string(index=False))

    print("\n=== v5 PAIRWISE WILCOXON AUDIT (RAW TWO-SIDED p-VALUES & RANK-BISERIAL r) ===")
    print(df_pairwise[["Algo_A", "Algo_B", "diff_HV", "p_HV", "r_HV", "diff_IGD", "p_IGD", "r_IGD", "p_E_drag_kJ", "p_Risk_R"]].to_string(index=False))

    rep_rows = []
    print("\n=== v5 REPRESENTATIVE PATHS EXACT SHAPELY AUDIT ===")
    for name in ["A*", "NSGA-II", "NSGA-II+Refine", "MOPSO", "IMQGA"]:
        m = ev.evaluate_single_polyline_exact(rep_paths[name], is_piecewise_grid=(name == "A*"))
        rep_rows.append({"Algorithm": name, "Rep_Seed": rep_seeds[name], **m})
        kappa_str = f"{m['max_kappa']:.4f} (R={m['min_turn_radius']:.1f}m)" if np.isfinite(m["max_kappa"]) else "N/A (45.0 deg)"
        print(
            f"  {name:<15s} (seed={str(rep_seeds[name]):<4s}) | L={m['L']:7.2f} m | E_drag={m['E_drag_kJ']:6.2f} kJ | R={m['R']:.4f} | "
            f"max_vr={m['max_vr']:.2f} m/s | kappa={kappa_str:<20s} | ds_max={m['ds_max']:5.2f} m | "
            f"min_obs={m['min_obs']:5.2f} m (EDF={m['edf_min_obs']:5.2f} m, bias={m['edf_bias']:+.2f} m)"
        )
    df_rep = pd.DataFrame(rep_rows)

    if args.no_save:
        print(f"\n[Diagnostic mode: no files written] Total runtime: {time.time() - t0:.1f} s")
        return

    script_dir = Path(__file__).resolve().parent
    out_dir = script_dir.parent / "02_Experiment_Data"
    out_dir.mkdir(parents=True, exist_ok=True)

    poly_payload = {
        "turbines": [np.asarray(p.exterior.coords).tolist() for p in turbines],
        "shoals": [np.asarray(p.exterior.coords).tolist() for p in shoals],
        "substations": [np.asarray(p.exterior.coords).tolist() for p in substations],
    }

    npz_path = out_dir / "windfarm_experiment_data.npz"
    np.savez(
        npz_path, domain=domain, start=start, goal=goal, safety_margin=np.array(safety_margin),
        discrete_delta=np.array(discrete_delta), obstacles_json=np.array(json.dumps(poly_payload)),
        astar_metrics_json=np.array(json.dumps({k: (None if (isinstance(v, float) and np.isnan(v)) else v) for k, v in m_astar.items()})),
        current_speed_range=np.array([float(speed_grid.min()), float(speed_grid.max())]),
        current_scale=np.array(float(current_scale)),
        ref_front_contrib_json=np.array(json.dumps(ref_contrib)),
        theta_diag_json=np.array(json.dumps(theta_summary)),
        rep_seeds_json=np.array(json.dumps(rep_seeds)),
        X=X, Y=Y, U=U, V=V,
        path_astar=rep_paths["A*"], path_nsga2=rep_paths["NSGA-II"],
        path_nsga2_ref=rep_paths["NSGA-II+Refine"],
        path_mopso=rep_paths["MOPSO"], path_imqga=rep_paths["IMQGA"],
        front_nsga2=rep_fronts["NSGA-II"], front_nsga2_ref=rep_fronts["NSGA-II+Refine"],
        front_mopso=rep_fronts["MOPSO"], front_imqga=rep_fronts["IMQGA"],
        nfe_grid=nfe_grid,
        hv_nsga2=hv_curves["NSGA-II"], hv_nsga2_ref=hv_curves["NSGA-II+Refine"],
        hv_mopso=hv_curves["MOPSO"],
        hv_qgabase=hv_curves["QGA-Base"], hv_imqga_v1=hv_curves["IMQGA-v1"],
        hv_imqga_v2=hv_curves["IMQGA-v2"], hv_imqga=hv_curves["IMQGA"],
    )

    xlsx_path = out_dir / "windfarm_experiment_results.xlsx"
    with pd.ExcelWriter(xlsx_path, engine="openpyxl") as writer:
        df_summary[df_summary["Algorithm"].isin(["NSGA-II", "NSGA-II+Refine", "MOPSO", "IMQGA"])].to_excel(writer, sheet_name="1_Main_Comparison_30Runs", index=False)
        df_summary[df_summary["Algorithm"].isin(["QGA-Base", "IMQGA-v1", "IMQGA-v2", "IMQGA"])].to_excel(writer, sheet_name="2_Ablation_Study_30Runs", index=False)
        df_pairwise.to_excel(writer, sheet_name="2b_Pairwise_Wilcoxon_Audit", index=False)
        df_rep.to_excel(writer, sheet_name="3_Representative_Paths", index=False)
        df_raw.to_excel(writer, sheet_name="4_All_Raw_30Runs", index=False)
        for sh, nm in [("5_Waypoints_Astar", "A*"), ("6_Waypoints_NSGA2", "NSGA-II"),
                       ("7_Waypoints_NSGA2Ref", "NSGA-II+Refine"),
                       ("8_Waypoints_MOPSO", "MOPSO"), ("9_Waypoints_IMQGA", "IMQGA")]:
            p = rep_paths[nm]
            pd.DataFrame({"Index": np.arange(len(p)), "X_m": np.round(p[:, 0], 3), "Y_m": np.round(p[:, 1], 3)}).to_excel(writer, sheet_name=sh, index=False)

    df_raw.to_csv(out_dir / "windfarm_results_30runs.csv", index=False)
    df_summary.to_csv(out_dir / "windfarm_summary_30runs.csv", index=False)
    df_pairwise.to_csv(out_dir / "windfarm_pairwise_wilcoxon.csv", index=False)
    print(f"\nSaved all v5 outputs to {out_dir}")
    print(f"Total v5 benchmark runtime: {time.time() - t0:.1f} s")


if __name__ == "__main__":
    main()
