#!/usr/bin/env python3
"""
19_lsoa_burden_choropleth_log_and_core_zoom.py

Supersedes the discrete-bin version of notebook 19 per updated instructions:
spatial burden maps now use a CONTINUOUS logarithmic colour scale (matching
the reference figure "Figure 11. Spatial distribution of total estimated
office worker-hour burden by LSOA using logarithmic colour normalisation"),
not discrete Top-1%/Top-5%/... bins.

This script produces TWO figures, both with the three standard map elements
(north arrow, scale bar, legend):
  1. fig_11_lsoa_burden_log_full.png       - full Greater London extent
  2. fig_11b_lsoa_burden_log_core_zoom.png - zoomed-in central London core,
     WITH borough boundaries and borough name labels added.

Pure Python (stdlib sqlite3/struct/zipfile/re + numpy + pandas + matplotlib):
no geopandas/shapely required.

Borough boundaries are not a separate source file in this project - they are
reconstructed here in two steps: (a) every LSOA within the zoom box is
assigned to a borough via nearest-neighbour majority vote against ~150k
geolocated incidents' IncGeo_BoroughName field from the raw 2018-2023 LFB
file (a field LFB records directly per incident, independent of the LSOA
lookup), then (b) LSOA polygon edges are dissolved into a borough outline by
cancelling every edge shared by two same-borough LSOAs (edge-count == 2) and
keeping edges that occur exactly once (the outer boundary).

Outputs are written to F:\\dissertation_fire_disruption\\AAAAA2608\\pic
(adjust ROOT if running outside this project's folder layout). PNGs are
saved at 200 dpi, comfortably under the 20 MB size limit (typically 2-6 MB).
"""
# %%
from __future__ import annotations
import re
import html
import struct
import sqlite3
import zipfile
from pathlib import Path
from collections import Counter, defaultdict

import numpy as np
import pandas as pd
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import matplotlib.patches as mpatches
import matplotlib.patheffects as patheffects
from matplotlib.colors import LogNorm
from matplotlib.path import Path as MplPath
from matplotlib.patches import PathPatch
from matplotlib.collections import LineCollection
from matplotlib.cm import ScalarMappable

ROOT = Path("/sessions/elegant-peaceful-goodall/mnt/dissertation_fire_disruption")
SRC_12C = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_corrected_two_family_population_records.csv"
SRC_LSOA_GPKG = ROOT / "data_processed" / "london_lsoa_2021_bgc.gpkg"
SRC_RAW_XLSX = ROOT / "data_raw" / "LFB Incident data from 2018 - 2023.xlsx"
OUT_DIR = ROOT / "AAAAA2608" / "pic"
OUT_DIR.mkdir(parents=True, exist_ok=True)

CMAP = "YlOrRd"  # matches the reference figure's yellow-orange-red log colour scale
NO_DATA_COLOR = "#E0E0E0"

# %%
# ---------------------------------------------------------------------------
# GeoPackage WKB parsing (no shapely/geopandas required)
# ---------------------------------------------------------------------------
def parse_gpkg_geom(blob):
    assert blob[0:2] == b"GP"
    flags = blob[3]
    envelope_code = (flags >> 1) & 0x07
    envelope_bytes = {0: 0, 1: 32, 2: 48, 3: 48, 4: 64}.get(envelope_code, 0)
    offset = 4 + 4 + envelope_bytes  # magic+version+flags(4) + srid(4) + envelope
    return parse_wkb(blob, offset)


def parse_wkb(buf, offset):
    order_byte = buf[offset]; offset += 1
    bo = "<" if order_byte == 1 else ">"
    geom_type = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
    parts = []
    if geom_type == 6:  # MultiPolygon
        n = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
        for _ in range(n):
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
        npts = struct.unpack_from(bo + "I", buf, offset)[0]; offset += 4
        vals = struct.unpack_from(bo + f"{npts * 2}d", buf, offset)
        offset += 16 * npts
        rings.append(list(zip(vals[0::2], vals[1::2])))
    return (rings[0], rings[1:]), offset


def ring_to_path_verts_codes(ring):
    verts = list(ring)
    if verts[-1] != verts[0]:
        verts.append(verts[0])
    codes = [MplPath.MOVETO] + [MplPath.LINETO] * (len(verts) - 2) + [MplPath.CLOSEPOLY]
    return verts, codes


def parts_to_pathpatch(parts, **kwargs):
    all_verts, all_codes = [], []
    for exterior, holes in parts:
        v, c = ring_to_path_verts_codes(exterior)
        all_verts += v; all_codes += c
        for hole in holes:
            v, c = ring_to_path_verts_codes(hole)
            all_verts += v; all_codes += c
    return PathPatch(MplPath(all_verts, all_codes), **kwargs)


def centroid_of(parts):
    xs = [x for ext, _ in parts for x, y in ext]
    ys = [y for ext, _ in parts for x, y in ext]
    return float(np.mean(xs)), float(np.mean(ys))


# %%
# ---------------------------------------------------------------------------
# 1. Load all London LSOA boundaries
# ---------------------------------------------------------------------------
print("Loading LSOA boundaries...")
conn = sqlite3.connect(str(SRC_LSOA_GPKG))
cur = conn.cursor()
cur.execute("SELECT LSOA21CD, LSOA21NM, geom FROM london_lsoa_2021_bgc")
lsoa_geoms, lsoa_names = {}, {}
all_x, all_y = [], []
for code, name, blob in cur.fetchall():
    parts = parse_gpkg_geom(blob)
    lsoa_geoms[code] = parts
    lsoa_names[code] = name
    for ext, _ in parts:
        for x, y in ext:
            all_x.append(x); all_y.append(y)
conn.close()
FULL_MINX, FULL_MAXX, FULL_MINY, FULL_MAXY = min(all_x), max(all_x), min(all_y), max(all_y)
print(f"Loaded {len(lsoa_geoms)} LSOA boundaries.")

# %%
# ---------------------------------------------------------------------------
# 2. Aggregate worker-hours to LSOA level (n = 10,732 complete-case cohort)
# ---------------------------------------------------------------------------
raw = pd.read_csv(SRC_12C, low_memory=False)
df = raw[raw["worker_hours"].notna() & raw["workers"].notna() & raw["disruption_hours"].notna()].copy()
assert len(df) == 10732

lsoa_burden = df.groupby("LSOA21CD", dropna=True)["worker_hours"].sum()
burden_by_code = lsoa_burden.to_dict()
print(f"LSOAs with recorded office burden: {len(burden_by_code)} of {len(lsoa_geoms)} "
      f"({len(burden_by_code) / len(lsoa_geoms) * 100:.1f}%)")

VMIN = max(1.0, min(burden_by_code.values()))
VMAX = max(burden_by_code.values())
norm = LogNorm(vmin=VMIN, vmax=VMAX)
cmap = plt.get_cmap(CMAP)


def burden_color(code):
    v = burden_by_code.get(code)
    if v is None or v <= 0:
        return NO_DATA_COLOR
    return cmap(norm(v))


# %%
# ---------------------------------------------------------------------------
# 3. Shared drawing helpers: north arrow, scale bar, "no data" legend patch
# ---------------------------------------------------------------------------
def add_north_arrow(ax, minx, maxx, miny, maxy):
    arrow_x = maxx - (maxx - minx) * 0.06
    arrow_y_base = maxy - (maxy - miny) * 0.14
    arrow_len = (maxy - miny) * 0.07
    ax.annotate("N", xy=(arrow_x, arrow_y_base + arrow_len), xytext=(arrow_x, arrow_y_base),
                arrowprops=dict(facecolor="black", width=4, headwidth=14, headlength=12),
                ha="center", va="center", fontsize=13, fontweight="bold", xycoords="data")


def add_scale_bar(ax, minx, maxx, miny, maxy, km):
    bar_m = km * 1000
    bar_x0 = maxx - (maxx - minx) * 0.30
    bar_x1 = bar_x0 + bar_m
    bar_y = miny + (maxy - miny) * 0.035
    ax.plot([bar_x0, bar_x1], [bar_y, bar_y], color="black", linewidth=4, solid_capstyle="butt", zorder=6)
    for x in (bar_x0, bar_x1):
        ax.plot([x, x], [bar_y - (maxy - miny) * 0.006, bar_y + (maxy - miny) * 0.006],
                color="black", linewidth=2, zorder=6)
    ax.text((bar_x0 + bar_x1) / 2, bar_y + (maxy - miny) * 0.014, f"{km} km", ha="center", va="bottom", fontsize=10)


def add_no_data_legend(ax):
    patch = mpatches.Patch(facecolor=NO_DATA_COLOR, edgecolor="grey", label="No recorded office worker-hour burden")
    ax.legend(handles=[patch], loc="lower left", frameon=True, fontsize=9, borderpad=0.8)


def add_colorbar(fig, ax):
    sm = ScalarMappable(norm=norm, cmap=cmap)
    sm.set_array([])
    cbar = fig.colorbar(sm, ax=ax, fraction=0.035, pad=0.02)
    cbar.set_label("Total worker-hours (logarithmic colour scale)", fontsize=10)


# %%
# ---------------------------------------------------------------------------
# 4. FIGURE 11 - full Greater London extent, continuous log colour scale
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(12, 10))
for code, parts in lsoa_geoms.items():
    color = burden_color(code)
    patch = parts_to_pathpatch(parts, facecolor=color, edgecolor="white", linewidth=0.15, zorder=2)
    ax.add_patch(patch)

ax.set_xlim(FULL_MINX - 1000, FULL_MAXX + 1000)
ax.set_ylim(FULL_MINY - 1000, FULL_MAXY + 1000)
ax.set_aspect("equal")
ax.set_axis_off()
ax.set_title("Figure 11. Spatial distribution of total estimated office worker-hour burden by LSOA\n"
             "using logarithmic colour normalisation", fontsize=13.5, pad=12)

add_no_data_legend(ax)
add_north_arrow(ax, FULL_MINX, FULL_MAXX, FULL_MINY, FULL_MAXY)
add_scale_bar(ax, FULL_MINX, FULL_MAXX, FULL_MINY, FULL_MAXY, km=10)
add_colorbar(fig, ax)

# mark the core-zoom box so the reader can see where Figure 11b comes from
CORE_X, CORE_Y = 530031, 180975  # median centroid of Top-5% burden LSOAs (data-driven, see notebook 19 history)
HALF_X, HALF_Y = 7000, 6500
core_minx, core_maxx = CORE_X - HALF_X, CORE_X + HALF_X
core_miny, core_maxy = CORE_Y - HALF_Y, CORE_Y + HALF_Y
rect = mpatches.Rectangle((core_minx, core_miny), core_maxx - core_minx, core_maxy - core_miny,
                           fill=False, edgecolor="black", linewidth=1.6, linestyle="--", zorder=6)
ax.add_patch(rect)
ax.annotate("Detail in\nFigure 11b", xy=(core_maxx, core_maxy), xytext=(core_maxx + 3500, core_maxy + 2500),
            fontsize=9, ha="left", va="bottom", arrowprops=dict(arrowstyle="-", color="black", linewidth=1))

fig.tight_layout()
out1 = OUT_DIR / "fig_11_lsoa_burden_log_full.png"
fig.savefig(out1, dpi=200)
plt.close(fig)
print("saved:", out1, f"({out1.stat().st_size / 1e6:.1f} MB)")

# %%
# ---------------------------------------------------------------------------
# 5. Assign each LSOA in the zoom box to a borough via nearest-neighbour
#    majority vote against geolocated incidents' IncGeo_BoroughName.
# ---------------------------------------------------------------------------
BUF = 3000
zminx, zmaxx = core_minx - BUF, core_maxx + BUF
zminy, zmaxy = core_miny - BUF, core_maxy + BUF

zoom_codes = [c for c, parts in lsoa_geoms.items()
              if any(zminx <= x <= zmaxx and zminy <= y <= zmaxy for ext, _ in parts for x, y in ext)]
print(f"LSOAs in zoom+buffer: {len(zoom_codes)}")

print("Parsing raw incident file for borough reference points (fast zip/regex parse)...")
with zipfile.ZipFile(SRC_RAW_XLSX) as z:
    ss_content = z.read("xl/sharedStrings.xml").decode("utf-8")
    sheet = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
si_blocks = re.findall(r"<si>(.*?)</si>", ss_content, re.S)
shared = [html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", b, re.S))) for b in si_blocks]
rows = sheet.split("</row>")
cell_re = re.compile(r'<c r="([A-Z]+)(\d+)"(?:[^>]*\st="([a-z]+)")?[^>]*>(?:<v>([^<]*)</v>)?')

points_x, points_y, points_b = [], [], []
for row in rows[1:]:
    east = north = borough = None
    for m in cell_re.finditer(row):
        col, rnum, ctype, val = m.groups()
        if col == "V":
            east = val
        elif col == "W":
            north = val
        elif col == "Q" and ctype == "s" and val is not None:
            borough = shared[int(val)]
    if east is None or north is None or borough is None:
        continue
    try:
        e, n = float(east), float(north)
    except ValueError:
        continue
    if zminx <= e <= zmaxx and zminy <= n <= zmaxy:
        points_x.append(e); points_y.append(n); points_b.append(borough)
points_x = np.array(points_x); points_y = np.array(points_y)
print(f"Geolocated incident points for borough reference: {len(points_x)}")

K = 25
lsoa_borough = {}
for code in zoom_codes:
    cx, cy = centroid_of(lsoa_geoms[code])
    d2 = (points_x - cx) ** 2 + (points_y - cy) ** 2
    idx = np.argpartition(d2, K)[:K]
    votes = Counter(points_b[i] for i in idx)
    lsoa_borough[code] = votes.most_common(1)[0][0]

borough_groups = defaultdict(list)
for code, b in lsoa_borough.items():
    borough_groups[b].append(code)

# %%
# ---------------------------------------------------------------------------
# 6. Dissolve LSOA polygons into borough outlines via edge-cancellation:
#    an edge shared by two same-borough LSOAs is internal (drop it); an edge
#    that appears only once is on the borough's outer boundary (keep it).
# ---------------------------------------------------------------------------
def edge_key(p1, p2, precision=1):
    a = (round(p1[0], precision), round(p1[1], precision))
    b = (round(p2[0], precision), round(p2[1], precision))
    return (a, b) if a <= b else (b, a)


borough_boundary_edges = {}
for b, codes in borough_groups.items():
    edge_count = Counter()
    edge_coords = {}
    for code in codes:
        for ext, holes in lsoa_geoms[code]:
            for ring in [ext] + holes:
                for i in range(len(ring) - 1):
                    k = edge_key(ring[i], ring[i + 1])
                    edge_count[k] += 1
                    edge_coords[k] = (ring[i], ring[i + 1])
    borough_boundary_edges[b] = [edge_coords[k] for k, c in edge_count.items() if c == 1]

# %%
# ---------------------------------------------------------------------------
# 7. FIGURE 11b - central London core, continuous log colour scale,
#    with borough boundaries and name labels
# ---------------------------------------------------------------------------
fig2, ax2 = plt.subplots(figsize=(12, 11))

for code in zoom_codes:
    color = burden_color(code)
    patch = parts_to_pathpatch(lsoa_geoms[code], facecolor=color, edgecolor="#999999", linewidth=0.35, zorder=2)
    ax2.add_patch(patch)

# borough boundaries (thicker, dark line) on top of the LSOA fills
segs = [seg for edges in borough_boundary_edges.values() for seg in edges]
lc = LineCollection(segs, colors="black", linewidths=1.4, zorder=4)
ax2.add_collection(lc)

# borough name labels, only for boroughs whose member LSOAs sit mostly inside
# the (non-buffered) core box, to avoid clutter from edge-clipped boroughs
for b, codes in borough_groups.items():
    cxs = [centroid_of(lsoa_geoms[c])[0] for c in codes]
    cys = [centroid_of(lsoa_geoms[c])[1] for c in codes]
    lx, ly = float(np.mean(cxs)), float(np.mean(cys))
    if core_minx + 300 <= lx <= core_maxx - 300 and core_miny + 300 <= ly <= core_maxy - 300:
        ax2.text(lx, ly, b.title(), ha="center", va="center", fontsize=10.5, fontweight="bold",
                  color="black", zorder=5,
                  path_effects=[patheffects.withStroke(linewidth=2.5, foreground="white")])

ax2.set_xlim(core_minx, core_maxx)
ax2.set_ylim(core_miny, core_maxy)
ax2.set_aspect("equal")
ax2.set_axis_off()
ax2.set_title("Figure 11b. Central London detail: office worker-hour burden by LSOA\n"
              "with borough boundaries, logarithmic colour normalisation", fontsize=13.5, pad=12)

add_no_data_legend(ax2)
add_north_arrow(ax2, core_minx, core_maxx, core_miny, core_maxy)
add_scale_bar(ax2, core_minx, core_maxx, core_miny, core_maxy, km=2)
add_colorbar(fig2, ax2)

fig2.tight_layout()
out2 = OUT_DIR / "fig_11b_lsoa_burden_log_core_zoom.png"
fig2.savefig(out2, dpi=200)
plt.close(fig2)
print("saved:", out2, f"({out2.stat().st_size / 1e6:.1f} MB)")

# %%
# ---------------------------------------------------------------------------
# 8. FIGURE 12 - working-hour sensitivity companion map: full Greater London
#    extent, but restricted to incidents called on a weekday 09:00-17:00
#    (the primary "core office hours" monetary scenario used throughout
#    Chapter 4), same continuous log colour scale as Figure 11, so the two
#    are directly comparable side by side.
# ---------------------------------------------------------------------------
SRC_12C_COST_RECORDS = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_office_incident_cost_records.csv"
SCENARIO = "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"

cost_cols = ["DateOfCall", "HourOfCall", "scenario", "valid_population_and_time",
             "workers", "disruption_hours", "worker_hours", "LSOA21CD"]
cr = pd.read_csv(SRC_12C_COST_RECORDS, usecols=cost_cols, low_memory=False)
cr_valid = cr["valid_population_and_time"].astype(bool)
cr_base = cr.loc[cr["scenario"].eq(SCENARIO) & cr_valid].copy()
cr_base = cr_base[cr_base["worker_hours"].notna() & cr_base["workers"].notna() & cr_base["disruption_hours"].notna()].copy()
assert len(cr_base) == 10732, len(cr_base)

cr_base["DateOfCall"] = pd.to_datetime(cr_base["DateOfCall"])
cr_base["weekday"] = cr_base["DateOfCall"].dt.weekday
cr_base["hour"] = cr_base["HourOfCall"].astype(int)
core_mask = cr_base["weekday"].between(0, 4) & cr_base["hour"].ge(9) & cr_base["hour"].lt(17)
core_df = cr_base.loc[core_mask]
print(f"Core weekday 09:00-17:00 incidents: {len(core_df)} of {len(cr_base)} "
      f"({len(core_df) / len(cr_base) * 100:.1f}% of the complete-case cohort)")

core_burden_by_code = core_df.groupby("LSOA21CD", dropna=True)["worker_hours"].sum().to_dict()

# same colour normalisation as Figure 11 (VMIN/VMAX/cmap/norm) so shades are
# directly comparable between the all-times and core-hours maps
def core_burden_color(code):
    v = core_burden_by_code.get(code)
    if v is None or v <= 0:
        return NO_DATA_COLOR
    return cmap(norm(v))

fig3, ax3 = plt.subplots(figsize=(12, 10))
for code, parts in lsoa_geoms.items():
    color = core_burden_color(code)
    patch = parts_to_pathpatch(parts, facecolor=color, edgecolor="white", linewidth=0.15, zorder=2)
    ax3.add_patch(patch)

ax3.set_xlim(FULL_MINX - 1000, FULL_MAXX + 1000)
ax3.set_ylim(FULL_MINY - 1000, FULL_MAXY + 1000)
ax3.set_aspect("equal")
ax3.set_axis_off()
ax3.set_title("Figure 12. Spatial distribution of office worker-hour burden by LSOA,\n"
              "restricted to weekday 09:00-17:00 incidents (core working hours), logarithmic colour scale",
              fontsize=13, pad=12)

add_no_data_legend(ax3)
add_north_arrow(ax3, FULL_MINX, FULL_MAXX, FULL_MINY, FULL_MAXY)
add_scale_bar(ax3, FULL_MINX, FULL_MAXX, FULL_MINY, FULL_MAXY, km=10)
add_colorbar(fig3, ax3)

fig3.tight_layout()
out3 = OUT_DIR / "fig_12_lsoa_burden_log_core_hours.png"
fig3.savefig(out3, dpi=200)
plt.close(fig3)
print("saved:", out3, f"({out3.stat().st_size / 1e6:.1f} MB)")

print("\nDONE.")
