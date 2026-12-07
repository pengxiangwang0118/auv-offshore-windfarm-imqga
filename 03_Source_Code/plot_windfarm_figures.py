"""
Publication-Grade Figure Suite for Shallow Offshore Wind Farm Multi-Objective
Path Planning Benchmark (v5-A Streamlined).
Strictly decoupled & 100% relative paths: reads exclusively from
../02_Experiment_Data/windfarm_experiment_data.npz and windfarm_results_30runs.csv,
and writes the three primary figures to ../01_Paper_Figures/:
  - fig1_windfarm_path_comparison (.pdf, .png @ 600 dpi)
  - fig2_pareto_and_convergence   (.pdf, .png @ 600 dpi, horizontal 1x2, 6 MO algos, Median + IQR)
  - fig3_ablation_and_boxplots    (.pdf, .png @ 600 dpi, clean 5-panel layout: 2 top + 3 bottom)
"""

import json
from pathlib import Path
import numpy as np
import pandas as pd
import matplotlib as mpl
import matplotlib.pyplot as plt
from matplotlib.gridspec import GridSpec
from matplotlib.patches import Polygon as MplPolygon, Circle, Patch
from matplotlib.lines import Line2D
from matplotlib.legend_handler import HandlerBase
from matplotlib.colors import LinearSegmentedColormap
from matplotlib.ticker import MultipleLocator
from mpl_toolkits.axes_grid1 import make_axes_locatable
from shapely.geometry import Polygon, MultiPolygon
from shapely.ops import unary_union
from shapely import affinity, contains_xy


mpl.rcParams.update({
    "font.family": "serif",
    "font.serif": ["Times New Roman", "Liberation Serif", "Nimbus Roman", "DejaVu Serif"],
    "mathtext.fontset": "stix",
    "font.size": 10.5,
    "axes.labelsize": 11.0,
    "xtick.labelsize": 9.8,
    "ytick.labelsize": 9.8,
    "legend.fontsize": 9.2,
    "axes.linewidth": 0.85,
    "xtick.direction": "in",
    "ytick.direction": "in",
    "xtick.major.size": 3.8,
    "ytick.major.size": 3.8,
    "xtick.major.width": 0.8,
    "ytick.major.width": 0.8,
    "hatch.linewidth": 0.55,
    "pdf.fonttype": 42,
    "ps.fonttype": 42,
    "svg.fonttype": "none",
})


class _TurbineProxy:
    pass


class _ShoalProxy:
    pass


class _SubstationProxy:
    pass


class HandlerTurbine(HandlerBase):
    def create_artists(self, legend, orig_handle, xdescent, ydescent, width, height, fontsize, trans):
        cx, cy = xdescent + 0.5 * width, ydescent + 0.5 * height
        r_out = 0.42 * height
        c1 = Circle((cx, cy), r_out, facecolor="#5A646E", edgecolor="#2F3740", linewidth=0.75, alpha=0.92, transform=trans)
        c2 = Circle((cx, cy), r_out * 0.38, facecolor="#E2E8F0", edgecolor="#2F3740", linewidth=0.5, transform=trans)
        return [c1, c2]


class HandlerShoal(HandlerBase):
    def create_artists(self, legend, orig_handle, xdescent, ydescent, width, height, fontsize, trans):
        cx, cy = xdescent + 0.5 * width, ydescent + 0.5 * height
        rx, ry = 0.48 * width, 0.36 * height
        ang = np.linspace(0, 2 * np.pi, 24, endpoint=False)
        mod = 1.0 + 0.08 * np.cos(2 * ang + 0.5) + 0.05 * np.cos(3 * ang - 0.3)
        bx, by = rx * mod * np.cos(ang), ry * mod * np.sin(ang)
        th = np.deg2rad(14.0)
        rx_r = bx * np.cos(th) - by * np.sin(th)
        ry_r = bx * np.sin(th) + by * np.cos(th)
        artists = []
        for s, col, al in [(1.0, "#D9B382", 0.24), (0.72, "#C89A63", 0.36), (0.45, "#B58046", 0.50)]:
            pts = np.column_stack([cx + s * rx_r, cy + s * ry_r])
            artists.append(MplPolygon(pts, closed=True, facecolor=col, edgecolor="none", alpha=al, transform=trans))
        return artists


class HandlerSubstation(HandlerBase):
    def create_artists(self, legend, orig_handle, xdescent, ydescent, width, height, fontsize, trans):
        x0, y0 = xdescent + 0.06 * width, ydescent + 0.12 * height
        w, h = 0.88 * width, 0.76 * height
        pts = np.array([[x0, y0], [x0 + w, y0], [x0 + w, y0 + h], [x0, y0 + h]])
        p1 = MplPolygon(pts, closed=True, facecolor="#4F7CA6", edgecolor="none", alpha=0.16, transform=trans)
        p2 = MplPolygon(pts, closed=True, facecolor="none", edgecolor="#4A7296", hatch="////", linewidth=0.0, alpha=0.38, transform=trans)
        p3 = MplPolygon(pts, closed=True, facecolor="none", edgecolor="#2F557A", linestyle="--", linewidth=0.95, alpha=0.90, transform=trans)
        return [p1, p2, p3]


def sample_polyline(path, step=2.5):
    samples = []
    for i in range(len(path) - 1):
        p0, p1 = path[i], path[i + 1]
        n = max(2, int(np.ceil(np.hypot(p1[0] - p0[0], p1[1] - p0[1]) / step)))
        t = np.linspace(0.0, 1.0, n, endpoint=(i == len(path) - 2))
        samples.append(p0[None, :] + t[:, None] * (p1 - p0)[None, :])
    return np.vstack(samples)


def _add_shapely_boundary(ax, geom, **kwargs):
    polys = list(geom.geoms) if isinstance(geom, MultiPolygon) else [geom]
    for poly in polys:
        ax.add_patch(MplPolygon(np.asarray(poly.exterior.coords), closed=True, facecolor="none", **kwargs))


# ==============================================================================
# Figure 1: 2D Offshore Wind Farm Nautical-Chart Path Comparison
# ==============================================================================

def plot_fig1(data, out_dir: Path):
    poly_payload = json.loads(str(data["obstacles_json"]))
    turbines = [Polygon(c) for c in poly_payload["turbines"]]
    shoals = [Polygon(c) for c in poly_payload["shoals"]]
    substations = [Polygon(c) for c in poly_payload["substations"]]

    domain = data["domain"]
    start, goal = data["start"], data["goal"]
    safety_margin = float(data["safety_margin"])
    X, Y, U, V = data["X"], data["Y"], data["U"], data["V"]

    obs_union = unary_union(turbines + shoals + substations)
    safety_union = unary_union([p.buffer(safety_margin, join_style="round") for p in (turbines + shoals + substations)])

    fig, ax = plt.subplots(figsize=(6.8, 6.0), dpi=150)
    fig.patch.set_facecolor("white")
    ax.set_facecolor("#F8FAFC")

    speed = np.hypot(U, V)
    ocean_cmap = LinearSegmentedColormap.from_list(
        "nautical_ocean", ["#F8FBFE", "#EAF2F9", "#D6E6F3", "#BDD7EA", "#A2C5DF"], N=256
    )
    cf = ax.contourf(X, Y, speed, levels=np.linspace(0.0, 1.0, 21), vmin=0.0, vmax=1.0,
                     cmap=ocean_cmap, alpha=0.72, zorder=1.0, extend="neither")
    divider = make_axes_locatable(ax)
    cax = divider.append_axes("right", size="3.8%", pad=0.10)
    cbar = fig.colorbar(cf, cax=cax, ticks=[0.0, 0.2, 0.4, 0.6, 0.8, 1.0])
    cbar.set_label(r"Current Speed $|\mathbf{v}_c|$ ($\mathrm{m\cdot s^{-1}}$)", fontsize=10.5, labelpad=6)
    cbar.ax.set_ylim(0.0, 1.0)
    cbar.ax.tick_params(labelsize=9.5, direction="in", length=3.0, width=0.75)
    cbar.outline.set_linewidth(0.75)

    ax.grid(True, linestyle="--", linewidth=0.52, color="#94A3B8", alpha=0.25, zorder=1.5)

    # 3.0 m visual buffer strictly for streamline anti-occlusion against obstacle edges
    inside_mask = contains_xy(obs_union.buffer(3.0, join_style="round"), X, Y)
    total_mask = inside_mask | (speed < 0.085)
    U_m = np.where(total_mask, np.nan, U)
    V_m = np.where(total_mask, np.nan, V)

    ax.streamplot(X[0, :], Y[:, 0], U_m, V_m, color="#52789A", density=1.10,
                  linewidth=0.68, arrowsize=0.66, arrowstyle="->", minlength=0.18,
                  broken_streamlines=True, zorder=2.0)
    for coll in ax.collections:
        if coll.get_zorder() == 2.0:
            coll.set_alpha(0.38)
    for patch in ax.patches:
        if patch.get_zorder() == 2.0:
            patch.set_alpha(0.40)

    _add_shapely_boundary(ax, safety_union, edgecolor="#64748B", linestyle=":", linewidth=0.75, alpha=0.64, zorder=2.8)

    for poly in turbines:
        c = poly.centroid
        r = np.sqrt(poly.area / np.pi)
        ax.add_patch(MplPolygon(np.asarray(poly.exterior.coords), closed=True,
                                facecolor="#5A646E", edgecolor="#2F3740", linewidth=0.72, alpha=0.92, zorder=3.0))
        ax.add_patch(Circle((c.x, c.y), r * 0.36, facecolor="#E2E8F0", edgecolor="#2F3740", linewidth=0.50, zorder=3.1))

    for poly in shoals:
        for s, col, al in [(1.0, "#D9B382", 0.22), (0.73, "#C89A63", 0.34), (0.46, "#B58046", 0.46)]:
            sub = poly if s == 1.0 else affinity.scale(poly, xfact=s, yfact=s, origin="centroid")
            ax.add_patch(MplPolygon(np.asarray(sub.exterior.coords), closed=True,
                                    facecolor=col, edgecolor="none", alpha=al, zorder=3.0))

    for poly in substations:
        coords = np.asarray(poly.exterior.coords)
        ax.add_patch(MplPolygon(coords, closed=True, facecolor="#4F7CA6", edgecolor="none", alpha=0.14, zorder=3.0))
        ax.add_patch(MplPolygon(coords, closed=True, facecolor="none", edgecolor="#4A7296", hatch="///", linewidth=0.0, alpha=0.34, zorder=3.05))
        ax.add_patch(MplPolygon(coords, closed=True, facecolor="none", edgecolor="#2F557A", linestyle="--", linewidth=1.0, alpha=0.88, zorder=3.10))

    p_as = sample_polyline(data["path_astar"], step=2.5)
    p_ns = sample_polyline(data["path_nsga2"], step=2.5)
    p_nr = sample_polyline(data["path_nsga2_ref"], step=2.5)
    p_mp = sample_polyline(data["path_mopso"], step=2.5)
    p_im = sample_polyline(data["path_imqga"], step=2.5)

    ax.plot(p_as[:, 0], p_as[:, 1], color="#374151", ls="--", lw=1.30, marker="s", ms=3.2,
            mfc="#374151", mec="white", mew=0.4, markevery=(0.03, 0.14), zorder=4.0)
    ax.plot(p_ns[:, 0], p_ns[:, 1], color="#6A51A3", ls="-.", lw=1.35, marker="^", ms=3.8,
            mfc="#6A51A3", mec="white", mew=0.4, markevery=(0.06, 0.14), zorder=4.1)
    ax.plot(p_nr[:, 0], p_nr[:, 1], color="#0D9488", ls=(0, (4.0, 1.5, 1.0, 1.5)), lw=1.45, marker="v", ms=3.8,
            mfc="#0D9488", mec="white", mew=0.4, markevery=(0.09, 0.14), zorder=4.2)
    ax.plot(p_mp[:, 0], p_mp[:, 1], color="#D97706", ls=(0, (2.2, 1.5)), lw=1.40, marker="D", ms=3.3,
            mfc="#D97706", mec="white", mew=0.4, markevery=(0.12, 0.14), zorder=4.3)
    ax.plot(p_im[:, 0], p_im[:, 1], color="#C0392B", ls="-", lw=2.35, marker="o", ms=4.1,
            mfc="#C0392B", mec="white", mew=0.55, markevery=(0.05, 0.145), zorder=5.0)

    ax.plot(start[0], start[1], marker="o", ms=7.8, mfc="#15803D", mec="white", mew=0.95, ls="none", zorder=6.0)
    ax.plot(goal[0], goal[1], marker="*", ms=13.5, mfc="#1F4E79", mec="white", mew=0.65, ls="none", zorder=6.0)

    ax.set_xlim(domain[0], domain[1])
    ax.set_ylim(domain[2], domain[3])
    ax.set_aspect("equal", adjustable="box")
    ax.set_xticks(np.arange(0, 1001, 200))
    ax.set_yticks(np.arange(0, 1001, 200))
    ax.tick_params(axis="both", which="both", top=True, right=True, direction="in", pad=4.5)
    ax.set_xlabel(r"$x$ (m)", labelpad=5)
    ax.set_ylabel(r"$y$ (m)", labelpad=5)

    algo_handles = [
        Line2D([0], [0], marker="o", color="none", mfc="#15803D", mec="white", mew=0.8, ms=7.0, label="Start"),
        Line2D([0], [0], marker="*", color="none", mfc="#1F4E79", mec="white", mew=0.55, ms=11.0, label="Goal"),
        Line2D([0], [0], color="#374151", ls="--", lw=1.30, marker="s", ms=3.3, mfc="#374151", mec="white", mew=0.4, label="A*"),
        Line2D([0], [0], color="#6A51A3", ls="-.", lw=1.35, marker="^", ms=3.8, mfc="#6A51A3", mec="white", mew=0.4, label="NSGA-II"),
        Line2D([0], [0], color="#0D9488", ls=(0, (4.0, 1.5, 1.0, 1.5)), lw=1.45, marker="v", ms=3.8, mfc="#0D9488", mec="white", mew=0.4, label="NSGA-II+Refine"),
        Line2D([0], [0], color="#D97706", ls=(0, (2.2, 1.5)), lw=1.40, marker="D", ms=3.4, mfc="#D97706", mec="white", mew=0.4, label="MOPSO"),
        Line2D([0], [0], color="#C0392B", ls="-", lw=2.30, marker="o", ms=4.1, mfc="#C0392B", mec="white", mew=0.55, label="IMQGA"),
    ]
    env_handles = [
        _TurbineProxy(),
        Line2D([0], [0], color="#64748B", ls=":", lw=1.05),
        _ShoalProxy(),
        _SubstationProxy(),
        Line2D([0], [0], color="#52789A", lw=0.95, marker=">", ms=4.0, alpha=0.65),
    ]
    env_labels = ["Turbine Monopile", "Safety Margin (15 m)", "Shoal", "Substation Zone", "Ocean Current"]
    handlers = {_TurbineProxy: HandlerTurbine(), _ShoalProxy: HandlerShoal(), _SubstationProxy: HandlerSubstation()}

    leg1 = ax.legend(handles=algo_handles, loc="lower center", bbox_to_anchor=(0.53, 1.072),
                     ncol=7, frameon=False, fontsize=8.0, handlelength=1.40, handletextpad=0.28, columnspacing=0.48, borderaxespad=0.0)
    ax.add_artist(leg1)
    leg2 = ax.legend(handles=env_handles, labels=env_labels, handler_map=handlers,
                     loc="lower center", bbox_to_anchor=(0.53, 1.010),
                     ncol=5, frameon=False, fontsize=8.2, handlelength=1.50, handletextpad=0.35, columnspacing=0.62, borderaxespad=0.0)

    extra = [leg1, leg2]
    for ext in ("pdf", "png"):
        kw = {"dpi": 600} if ext == "png" else {}
        fig.savefig(out_dir / f"fig1_windfarm_path_comparison.{ext}",
                    bbox_inches="tight", bbox_extra_artists=extra, pad_inches=0.08, **kw)
    plt.close(fig)


# ==============================================================================
# Figure 2: 3D Pareto Front (Median-HV Runs) & 6-Algorithm HV Convergence (Median + IQR)
# ==============================================================================

def plot_fig2(data, out_dir: Path):
    astar_m = json.loads(str(data["astar_metrics_json"]))
    f_ns = data["front_nsga2"]
    f_nr = data["front_nsga2_ref"]
    f_mp = data["front_mopso"]
    f_im = data["front_imqga"]

    fig = plt.figure(figsize=(11.4, 5.0), dpi=150)
    fig.patch.set_facecolor("white")
    ax1 = fig.add_subplot(1, 2, 1, projection="3d")
    ax2 = fig.add_subplot(1, 2, 2)

    # Panel (a): 3D Pareto fronts of the four MO baselines (median-HV runs) + single-objective A* reference
    ax1.set_facecolor("white")
    ax1.scatter(f_mp[:, 0], f_mp[:, 1], f_mp[:, 2], c="#D97706", marker="D", s=22, alpha=0.55, label="MOPSO")
    ax1.scatter(f_ns[:, 0], f_ns[:, 1], f_ns[:, 2], c="#6A51A3", marker="^", s=24, alpha=0.58, label="NSGA-II")
    ax1.scatter(f_nr[:, 0], f_nr[:, 1], f_nr[:, 2], c="#0D9488", marker="v", s=24, alpha=0.65, label="NSGA-II+Refine")
    ax1.scatter(f_im[:, 0], f_im[:, 1], f_im[:, 2], c="#C0392B", marker="o", s=34, edgecolors="white", linewidths=0.4, alpha=0.94, label="IMQGA (Proposed)")
    ax1.scatter([astar_m["L"]], [astar_m["E_drag_kJ"]], [astar_m["R"]],
                c="#374151", marker="s", s=58, edgecolors="white", linewidths=0.6, label="A* (Single-obj.)", zorder=10)

    ax1.xaxis.set_major_locator(MultipleLocator(50))
    ax1.set_xlabel(r"Path Length $L$ (m)", fontsize=9.8, labelpad=7)
    ax1.set_ylabel(r"Drag Energy $E_{\mathrm{drag}}$ (kJ)", fontsize=9.8, labelpad=6)
    ax1.set_zlabel(r"Safety Risk $R$", fontsize=9.8, labelpad=5)
    ax1.tick_params(labelsize=8.4, pad=2.5)
    ax1.view_init(elev=24, azim=128)
    ax1.xaxis.pane.fill = False
    ax1.yaxis.pane.fill = False
    ax1.zaxis.pane.fill = False
    ax1.legend(loc="upper left", frameon=False, fontsize=8.2, handletextpad=0.3)
    ax1.set_title("(a) Median-HV Pareto Fronts & A* Reference", fontsize=10.3, pad=6)

    # Panel (b): ALL 6 multi-objective algorithms with Median + IQR (25%-75%) shaded bands
    nfe = data["nfe_grid"]
    curves = [
        ("IMQGA (Proposed)", data["hv_imqga"], "#C0392B", "-", "o", 2.2),
        ("IMQGA-noRefine", data["hv_imqga_noref"], "#1F4E79", "--", "v", 1.5),
        ("QGA-Base", data["hv_qgabase"], "#64748B", ":", "x", 1.4),
        ("NSGA-II+Refine", data["hv_nsga2_ref"], "#0D9488", (0, (3, 1.2, 1, 1.2)), "s", 1.5),
        ("NSGA-II", data["hv_nsga2"], "#6A51A3", "-.", "^", 1.4),
        ("MOPSO", data["hv_mopso"], "#D97706", (0, (2.0, 1.4)), "D", 1.4),
    ]
    shaded_algos = ("IMQGA (Proposed)", "NSGA-II+Refine", "MOPSO")
    ymax_plot = 0.0
    for label, mat, col, ls, mk, lw in curves:
        med = np.median(mat, axis=0)
        q25 = np.percentile(mat, 25, axis=0)
        q75 = np.percentile(mat, 75, axis=0)
        ymax_plot = max(ymax_plot, float(np.max(q75)))
        ax2.plot(nfe, med, color=col, ls=ls, lw=lw, marker=mk, ms=4.0, mfc=col, mec="white", mew=0.35, label=label)
        if label in shaded_algos:
            ax2.fill_between(nfe, np.clip(q25, 0.0, 1.25), np.clip(q75, 0.0, 1.25), color=col, alpha=0.10, linewidth=0)

    shade_proxy = Patch(facecolor="#94A3B8", alpha=0.22, edgecolor="none", label="Band: IQR (25%–75%)")
    handles, labels = ax2.get_legend_handles_labels()
    handles.append(shade_proxy)
    labels.append("Band: IQR (25%–75%)")

    y_hi = max(0.88, min(1.05, ymax_plot + 0.06))
    ax2.axvline(3600, color="#64748B", ls="--", lw=0.95, alpha=0.75)
    ax2.text(3530, y_hi - 0.03, "Refine\n(3600–4000)", fontsize=8.0, color="#475569", ha="right", va="top")
    ax2.set_xlim(400, 4050)
    ax2.set_ylim(0.02, y_hi)
    ax2.set_xlabel("Number of Function Evaluations (NFEs)", fontsize=10.2, labelpad=5)
    ax2.set_ylabel("Hypervolume (HV)", fontsize=10.2, labelpad=5)
    ax2.tick_params(axis="both", top=True, right=True, direction="in", labelsize=9.0)
    ax2.grid(True, linestyle="--", linewidth=0.5, color="#94A3B8", alpha=0.30)
    # Place legend cleanly BELOW Panel (b) so it NEVER occludes MOPSO's lower-quartile shaded band
    leg2 = ax2.legend(handles=handles, labels=labels, loc="upper center", bbox_to_anchor=(0.50, -0.17),
                      ncol=3, frameon=True, facecolor="white", framealpha=0.95, edgecolor="#E2E8F0",
                      fontsize=7.8, columnspacing=0.90, handlelength=1.8, handletextpad=0.4)
    ax2.set_title("(b) HV Convergence (30 Runs, Median & IQR)", fontsize=10.2, pad=6)

    plt.tight_layout(w_pad=2.5)
    for ext in ("pdf", "png"):
        kw = {"dpi": 600} if ext == "png" else {}
        fig.savefig(out_dir / f"fig2_pareto_and_convergence.{ext}",
                    bbox_inches="tight", bbox_extra_artists=[leg2], pad_inches=0.08, **kw)
    plt.close(fig)


# ==============================================================================
# Figure 3: Clean 5-Panel Statistical Boxplots (Top: HV & IGD; Bottom: L, E_drag, R TOPSIS)
# ==============================================================================

def plot_fig3(df_raw, data, out_dir: Path):
    astar_m = json.loads(str(data["astar_metrics_json"]))
    order = ["NSGA-II", "NSGA-II+Refine", "MOPSO", "QGA-Base", "IMQGA-noRefine", "IMQGA"]
    short_labels = ["NSGA-II", "NSGA-II\n+Refine", "MOPSO", "QGA-\nBase", "IMQGA\n-noRefine", "IMQGA"]
    palette = ["#6A51A3", "#0D9488", "#D97706", "#64748B", "#1F4E79", "#C0392B"]

    fig = plt.figure(figsize=(12.2, 6.6), dpi=150)
    fig.patch.set_facecolor("white")
    gs = GridSpec(2, 6, figure=fig, hspace=0.42, wspace=0.68)

    ax_hv = fig.add_subplot(gs[0, 0:3])
    ax_igd = fig.add_subplot(gs[0, 3:6])
    ax_l = fig.add_subplot(gs[1, 0:2])
    ax_e = fig.add_subplot(gs[1, 2:4])
    ax_r = fig.add_subplot(gs[1, 4:6])

    panels = [
        (ax_hv, "HV", "Hypervolume (HV) ↑", None, "(a) Hypervolume (HV)"),
        (ax_igd, "IGD", "IGD ↓", None, "(b) Inverted Generational Distance (IGD)"),
        (ax_l, "Length_m", r"Path Length $L$ (m) ↓", astar_m["L"], r"(c) Path Length $L$ (TOPSIS)"),
        (ax_e, "E_drag_kJ", r"Drag Energy $E_{\mathrm{drag}}$ (kJ) ↓", astar_m["E_drag_kJ"], r"(d) Drag Energy $E_{\mathrm{drag}}$ (TOPSIS)"),
        (ax_r, "Risk_R", r"Static Safety Risk $R$ ↓", astar_m["R"], r"(e) Static Safety Risk $R$ (TOPSIS)"),
    ]

    for ax, col, ylabel, astar_ref, title in panels:
        vals = [df_raw.loc[df_raw["Algorithm"] == nm, col].dropna().values for nm in order]
        bp = ax.boxplot(vals, patch_artist=True, widths=0.52, showfliers=True, showmeans=True,
                        meanprops=dict(marker="D", markersize=3.8, markerfacecolor="white",
                                       markeredgecolor="#0F172A", markeredgewidth=0.75, zorder=5),
                        flierprops=dict(marker="o", markersize=3.2, markerfacecolor="#64748B", markeredgecolor="none", alpha=0.68),
                        medianprops=dict(color="white", linewidth=1.5),
                        whiskerprops=dict(color="#475569", linewidth=0.95),
                        capprops=dict(color="#475569", linewidth=0.95))
        for patch, c in zip(bp["boxes"], palette):
            patch.set_facecolor(c)
            patch.set_alpha(0.84)
            patch.set_edgecolor("#1E293B")
            patch.set_linewidth(0.8)

        all_v = np.concatenate(vals)
        vmin = float(np.min(all_v))
        vmax = float(np.max(all_v))
        if astar_ref is not None:
            ax.axhline(astar_ref, color="#374151", linestyle="--", linewidth=1.1, alpha=0.85, label="A* Reference")
            vmax_eff = max(vmax, astar_ref)
            vmin_eff = min(vmin, astar_ref)
            span = max(vmax_eff - vmin_eff, 1e-6)
            ax.set_ylim(vmin_eff - 0.10 * span, vmax_eff + 0.18 * span)
            ax.legend(loc="upper right", frameon=True, facecolor="white", framealpha=0.88, edgecolor="none", fontsize=8.4)
        else:
            span = max(vmax - vmin, 1e-6)
            y_lo = vmin - 0.10 * span
            if col in ("HV", "IGD"):
                y_lo = max(-0.02, y_lo)
            ax.set_ylim(y_lo, vmax + 0.10 * span)

        ax.set_xticks(range(1, len(order) + 1))
        ax.set_xticklabels(short_labels, fontsize=7.6 if astar_ref is not None else 8.2, rotation=24 if astar_ref is not None else 10, ha="right" if astar_ref is not None else "center")
        ax.set_ylabel(ylabel, fontsize=10.2)
        ax.set_title(title, fontsize=10.5, pad=6)
        ax.tick_params(axis="both", top=True, right=True, direction="in", labelsize=9.0)
        ax.grid(True, axis="y", linestyle="--", linewidth=0.5, color="#94A3B8", alpha=0.28)

    for ext in ("pdf", "png"):
        kw = {"dpi": 600} if ext == "png" else {}
        fig.savefig(out_dir / f"fig3_ablation_and_boxplots.{ext}", bbox_inches="tight", pad_inches=0.08, **kw)
    plt.close(fig)


def main():
    script_dir = Path(__file__).resolve().parent
    data_dir = script_dir.parent / "02_Experiment_Data"
    out_dir = script_dir.parent / "01_Paper_Figures"
    out_dir.mkdir(parents=True, exist_ok=True)

    data = np.load(data_dir / "windfarm_experiment_data.npz", allow_pickle=False)
    df_raw = pd.read_csv(data_dir / "windfarm_results_30runs.csv")

    plot_fig1(data, out_dir)
    plot_fig2(data, out_dir)
    plot_fig3(df_raw, data, out_dir)
    print(f"Successfully generated v5-A Fig 1, Fig 2, Fig 3 in {out_dir}")


if __name__ == "__main__":
    main()
