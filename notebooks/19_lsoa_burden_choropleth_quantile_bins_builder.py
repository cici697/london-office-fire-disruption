#!/usr/bin/env python3
"""
Pure-Python (stdlib sqlite3/struct + numpy + matplotlib) renderer for the LSOA
worker-hour burden choropleth with discrete quantile bins. Avoids geopandas/
shapely entirely by parsing the GeoPackage WKB geometry blobs directly, so it
runs in environments without a spatial stack installed.
"""
import sqlite3
import struct
from pathlib import Path

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
from matplotlib.path import Path as MplPath
from matplotlib.patches import PathPatch
from matplotlib.collections import PathCollection

ROOT = Path("/sessions/elegant-peaceful-goodall/mnt/dissertation_fire_disruption")
SRC_12C = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_corrected_two_family_population_records.csv"
SRC_LSOA_GPKG = ROOT / "data_processed" / "london_lsoa_2021_bgc.gpkg"
OUT_DIR = ROOT / "0408draft" / "figures"
OUT_DIR.mkdir(parents=True, exist_ok=True)
OUT_PNG = OUT_DIR / "fig_4_A_lsoa_burden_quantile_bins.png"


# ---------------------------------------------------------------------------
# GeoPackage WKB parsing (no shapely/geopandas required)
# ---------------------------------------------------------------------------
def parse_gpkg_geom(blob):
    assert blob[0:2] == b"GP"
    flags = blob[3]
    bo = "<" if (flags & 0x01) else ">"
    envelope_code = (flags >> 1) & 0x07
    envelope_bytes = {0: 0, 1: 32, 2: 48, 3: 48, 4: 64}.get(envelope_code, 0)
    offset = 4
    offset += 4 + envelope_bytes  # skip srid (4 bytes) + envelope
    return parse_wkb(blob, offset)


def parse_wkb(buf, offset):
    order_byte = buf[offset]; offset += 1
    bo = "<" if order_byte == 1 else ">"
    geom_type = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
    parts = []
    if geom_type == 6:  # MultiPolygon
        num_polys = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
        for _ in range(num_polys):
            poly, offset = parse_wkb_polygon(buf, offset)
            parts.append(poly)
    elif geom_type == 3:  # Polygon
        poly, offset = parse_wkb_polygon(buf, offset)
        parts.append(poly)
    else:
        raise ValueError(f"unsupported geom_type {geom_type}")
    return parts


def parse_wkb_polygon(buf, offset):
    order_byte = buf[offset]; offset += 1
    bo = "<" if order_byte == 1 else ">"
    geom_type = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
    assert geom_type == 3, geom_type
    num_rings = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
    rings = []
    for _ in range(num_rings):
        num_points = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
        vals = struct.unpack_from(bo + f"{num_points * 2}d", buf, offset)
        offset += 16 * num_points
        rings.append(list(zip(vals[0::2], vals[1::2])))
    return (rings[0], rings[1:]), offset


def ring_to_path_verts_codes(ring):
    verts = list(ring)
    codes = [MplPath.MOVETO] + [MplPath.LINETO] * (len(ring) - 2) + [MplPath.CLOSEPOLY]
    if verts[-1] != verts[0]:
        verts.append(verts[0])
        codes = [MplPath.MOVETO] + [MplPath.LINETO] * (len(verts) - 2) + [MplPath.CLOSEPOLY]
    return verts, codes


def parts_to_pathpatch(parts, **kwargs):
    """parts: list of (exterior_ring, [hole_rings]) -> a single compound PathPatch."""
    all_verts, all_codes = [], []
    for exterior, holes in parts:
        v, c = ring_to_path_verts_codes(exterior)
        all_verts += v; all_codes += c
        for hole in holes:
            v, c = ring_to_path_verts_codes(hole)
            all_verts += v; all_codes += c
    path = MplPath(all_verts, all_codes)
    return PathPatch(path, **kwargs)


# ---------------------------------------------------------------------------
# 1. Load LSOA boundaries (4,994 London LSOAs)
# ---------------------------------------------------------------------------
print("Loading LSOA boundaries...")
conn = sqlite3.connect(str(SRC_LSOA_GPKG))
cur = conn.cursor()
cur.execute("SELECT LSOA21CD, geom FROM london_lsoa_2021_bgc")
lsoa_geoms = {}
all_x, all_y = [], []
for code, blob in cur.fetchall():
    parts = parse_gpkg_geom(blob)
    lsoa_geoms[code] = parts
    for ext, holes in parts:
        for x, y in ext:
            all_x.append(x); all_y.append(y)
conn.close()
minx, maxx, miny, maxy = min(all_x), max(all_x), min(all_y), max(all_y)
print(f"Loaded {len(lsoa_geoms)} LSOA boundaries. Extent: x[{minx:.0f},{maxx:.0f}] y[{miny:.0f},{maxy:.0f}]")

# ---------------------------------------------------------------------------
# 2. Aggregate worker-hours to LSOA level (n = 10,732 complete-case cohort)
# ---------------------------------------------------------------------------
raw = pd.read_csv(SRC_12C, low_memory=False)
df = raw[raw["worker_hours"].notna() & raw["workers"].notna() & raw["disruption_hours"].notna()].copy()
assert len(df) == 10732

lsoa_burden = df.groupby("LSOA21CD", dropna=True)["worker_hours"].sum().reset_index()
lsoa_burden.columns = ["LSOA21CD", "total_worker_hours"]
lsoa_burden = lsoa_burden.sort_values("total_worker_hours", ascending=False).reset_index(drop=True)
n = len(lsoa_burden)
lsoa_burden["rank"] = np.arange(1, n + 1)
lsoa_burden["percentile"] = lsoa_burden["rank"] / n * 100
print(f"LSOAs with recorded office burden: {n} of {len(lsoa_geoms)} London LSOAs "
      f"({n/len(lsoa_geoms)*100:.1f}%); incidents with no LSOA link: {df['LSOA21CD'].isna().sum()}")


def assign_bin(pct):
    if pct <= 1:
        return "Top 1%"
    elif pct <= 5:
        return "Top 1-5%"
    elif pct <= 10:
        return "Top 5-10%"
    elif pct <= 25:
        return "Top 10-25%"
    elif pct <= 50:
        return "Top 25-50%"
    else:
        return "Bottom 50%"


BIN_ORDER = ["Top 1%", "Top 1-5%", "Top 5-10%", "Top 10-25%", "Top 25-50%", "Bottom 50%", "No recorded burden"]
BIN_COLORS = {
    "Top 1%": "#7F0000",
    "Top 1-5%": "#B30000",
    "Top 5-10%": "#E34A33",
    "Top 10-25%": "#FC8D59",
    "Top 25-50%": "#FDCC8A",
    "Bottom 50%": "#FEF0D9",
    "No recorded burden": "#E0E0E0",
}
lsoa_burden["burden_bin"] = lsoa_burden["percentile"].apply(assign_bin)
bin_share = (lsoa_burden.groupby("burden_bin")["total_worker_hours"].sum()
             / lsoa_burden["total_worker_hours"].sum() * 100)
print("Share of total worker-hours by bin:")
print(bin_share.reindex([b for b in BIN_ORDER if b in bin_share.index]).round(2))

code_to_bin = dict(zip(lsoa_burden["LSOA21CD"], lsoa_burden["burden_bin"]))

# ---------------------------------------------------------------------------
# 3. Plot
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(13, 10))

# draw "No recorded burden" LSOAs first (background), then coloured ones on top
by_bin = {b: [] for b in BIN_ORDER}
for code, parts in lsoa_geoms.items():
    b = code_to_bin.get(code, "No recorded burden")
    by_bin[b].append(parts)

for b in BIN_ORDER:
    for parts in by_bin[b]:
        patch = parts_to_pathpatch(parts, facecolor=BIN_COLORS[b], edgecolor="white", linewidth=0.15, zorder=2)
        ax.add_patch(patch)

ax.set_xlim(minx - 1000, maxx + 1000)
ax.set_ylim(miny - 1000, maxy + 1000)
ax.set_aspect("equal")
ax.set_axis_off()
ax.set_title(
    "Figure 4.6a. Office worker-hour burden by LSOA (concentration bands)",
    fontsize=15, pad=14,
)

legend_handles = []
for cat in BIN_ORDER:
    if cat == "No recorded burden":
        label = cat
    else:
        share = bin_share.get(cat, 0.0)
        label = f"{cat}  ({share:.1f}% of total burden)"
    legend_handles.append(mpatches.Patch(facecolor=BIN_COLORS[cat], edgecolor="grey", label=label))
ax.legend(handles=legend_handles, loc="lower left", frameon=True, fontsize=9.5,
          title="Total worker-hour burden rank", title_fontsize=10, borderpad=1)

# north arrow (top right)
arrow_x = maxx - (maxx - minx) * 0.06
arrow_y_base = maxy - (maxy - miny) * 0.10
arrow_len = (maxy - miny) * 0.06
ax.annotate("N", xy=(arrow_x, arrow_y_base + arrow_len), xytext=(arrow_x, arrow_y_base),
            arrowprops=dict(facecolor="black", width=4, headwidth=14, headlength=12),
            ha="center", va="center", fontsize=13, fontweight="bold", xycoords="data")

# scale bar (bottom right), drawn directly in projected metres (EPSG:27700)
bar_km = 10
bar_m = bar_km * 1000
bar_x0 = maxx - (maxx - minx) * 0.28
bar_x1 = bar_x0 + bar_m
bar_y = miny + (maxy - miny) * 0.03
ax.plot([bar_x0, bar_x1], [bar_y, bar_y], color="black", linewidth=4, solid_capstyle="butt", zorder=5)
for x in (bar_x0, bar_x1):
    ax.plot([x, x], [bar_y - (maxy - miny) * 0.005, bar_y + (maxy - miny) * 0.005], color="black", linewidth=2, zorder=5)
ax.text((bar_x0 + bar_x1) / 2, bar_y + (maxy - miny) * 0.012, f"{bar_km} km", ha="center", va="bottom", fontsize=10)

# ---------------------------------------------------------------------------
# 4. Determine the "core" zoom box (data-driven, not eyeballed): use the
#    median centroid of the Top-5% LSOAs, which sits in central London, and
#    a fixed radius. This naturally excludes distant single-LSOA outliers
#    (e.g. Heathrow, Croydon) which would otherwise stretch a min/max box.
# ---------------------------------------------------------------------------
def lsoa_centroid(parts):
    xs, ys = [], []
    for ext, holes in parts:
        for x, y in ext:
            xs.append(x); ys.append(y)
    return float(np.mean(xs)), float(np.mean(ys))


top5 = lsoa_burden[lsoa_burden["percentile"] <= 5].copy()
cx_list, cy_list = [], []
for code in top5["LSOA21CD"]:
    if code in lsoa_geoms:
        cx, cy = lsoa_centroid(lsoa_geoms[code])
        cx_list.append(cx); cy_list.append(cy)
core_x, core_y = float(np.median(cx_list)), float(np.median(cy_list))
print(f"Core cluster centre (median of Top-5% LSOA centroids): x={core_x:.0f}, y={core_y:.0f}")

HALF_X, HALF_Y = 7000, 6500  # metres either side of the centre -> ~14 x 13 km box
core_minx, core_maxx = core_x - HALF_X, core_x + HALF_X
core_miny, core_maxy = core_y - HALF_Y, core_y + HALF_Y

# draw the zoom-box outline on the full map so the reader can see where the
# detailed inset (Figure 4.6b) comes from
rect = mpatches.Rectangle((core_minx, core_miny), core_maxx - core_minx, core_maxy - core_miny,
                           fill=False, edgecolor="black", linewidth=1.6, linestyle="--", zorder=6)
ax.add_patch(rect)
ax.annotate("Detail in\nFigure 4.6b", xy=(core_maxx, core_maxy), xytext=(core_maxx + 4000, core_maxy + 3000),
            fontsize=9, ha="left", va="bottom",
            arrowprops=dict(arrowstyle="-", color="black", linewidth=1))

fig.text(
    0.5, 0.02,
    "Note: Burden is the sum of estimated worker-hours for complete-case office incidents within each LSOA "
    "(n = 10,732). LSOAs are ranked by total burden and grouped into discrete bins matching the top-share "
    "language used elsewhere in Chapter 4. LSOA boundaries: ONS, 2021.",
    ha="center", fontsize=8.5, wrap=True,
)

fig.tight_layout(rect=[0, 0.04, 1, 1])
fig.savefig(OUT_PNG, dpi=200)
plt.close(fig)
print("saved:", OUT_PNG)

# ---------------------------------------------------------------------------
# 5. Detailed zoomed inset of the central London core (Figure 4.6b)
# ---------------------------------------------------------------------------
OUT_PNG_CORE = OUT_DIR / "fig_4_6b_lsoa_burden_core_zoom.png"

fig2, ax2 = plt.subplots(figsize=(12, 11))

for b in BIN_ORDER:
    for parts in by_bin[b]:
        # quick bbox pre-check to skip polygons entirely outside the zoom box
        xs = [x for ext, _ in parts for x, y in ext]
        ys = [y for ext, _ in parts for x, y in ext]
        if max(xs) < core_minx or min(xs) > core_maxx or max(ys) < core_miny or min(ys) > core_maxy:
            continue
        patch = parts_to_pathpatch(parts, facecolor=BIN_COLORS[b], edgecolor="#666666", linewidth=0.45, zorder=2)
        ax2.add_patch(patch)

ax2.set_xlim(core_minx, core_maxx)
ax2.set_ylim(core_miny, core_maxy)
ax2.set_aspect("equal")
ax2.set_axis_off()
ax2.set_title("Figure 4.6b. Central London detail: office worker-hour burden by LSOA", fontsize=15, pad=12)

legend_handles2 = []
for cat in BIN_ORDER:
    if cat == "No recorded burden":
        label = cat
    else:
        share = bin_share.get(cat, 0.0)
        label = f"{cat}  ({share:.1f}% of total burden)"
    legend_handles2.append(mpatches.Patch(facecolor=BIN_COLORS[cat], edgecolor="grey", label=label))
ax2.legend(handles=legend_handles2, loc="lower left", frameon=True, fontsize=9.5,
           title="Total worker-hour burden rank", title_fontsize=10, borderpad=1)

# north arrow, scaled to the smaller extent
arrow_x2 = core_maxx - (core_maxx - core_minx) * 0.06
arrow_y_base2 = core_maxy - (core_maxy - core_miny) * 0.10
arrow_len2 = (core_maxy - core_miny) * 0.06
ax2.annotate("N", xy=(arrow_x2, arrow_y_base2 + arrow_len2), xytext=(arrow_x2, arrow_y_base2),
             arrowprops=dict(facecolor="black", width=4, headwidth=14, headlength=12),
             ha="center", va="center", fontsize=13, fontweight="bold", xycoords="data")

# scale bar, 2 km, appropriate for this zoom level
bar_km2 = 2
bar_m2 = bar_km2 * 1000
bar_x0_2 = core_maxx - (core_maxx - core_minx) * 0.22
bar_x1_2 = bar_x0_2 + bar_m2
bar_y2 = core_miny + (core_maxy - core_miny) * 0.03
ax2.plot([bar_x0_2, bar_x1_2], [bar_y2, bar_y2], color="black", linewidth=4, solid_capstyle="butt", zorder=5)
for x in (bar_x0_2, bar_x1_2):
    ax2.plot([x, x], [bar_y2 - (core_maxy - core_miny) * 0.006, bar_y2 + (core_maxy - core_miny) * 0.006],
              color="black", linewidth=2, zorder=5)
ax2.text((bar_x0_2 + bar_x1_2) / 2, bar_y2 + (core_maxy - core_miny) * 0.014, f"{bar_km2} km",
          ha="center", va="bottom", fontsize=10)

fig2.text(
    0.5, 0.015,
    "Note: Same data and colour bands as Figure 4.6, zoomed to the central London core (~14 x 13 km box centred "
    "on the median location of the Top-5% LSOAs). LSOA boundaries: ONS, 2021.",
    ha="center", fontsize=8.5, wrap=True,
)

fig2.tight_layout(rect=[0, 0.03, 1, 1])
fig2.savefig(OUT_PNG_CORE, dpi=220)
plt.close(fig2)
print("saved:", OUT_PNG_CORE)
