from __future__ import annotations

import json
import math
import struct
from pathlib import Path

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont


PROJECT_DIR = Path(__file__).resolve().parents[1]
OUT_DIR = PROJECT_DIR / "outputs" / "population_feasibility"
MAP_DIR = OUT_DIR / "maps"
MAP_DIR.mkdir(parents=True, exist_ok=True)

FINAL_BASELINE = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
NONRES_POP = OUT_DIR / "all_nonres_2021_2023_population_estimate_voa_lsoa.csv"
LSOA_SHP = (
    PROJECT_DIR
    / "data_raw"
    / "Lower_layer_Super_Output_Areas_December_2021_Boundaries_EW_BFC_V10_-7599572456947714539"
    / "LSOA_2021_EW_BFC_V10.shp"
)
LSOA_DBF = LSOA_SHP.with_suffix(".dbf")


COLORS = ["#F7FBFF", "#DEEBF7", "#C6DBEF", "#9ECAE1", "#6BAED6", "#3182BD", "#08519C"]
NO_DATA = "#F3F4F6"
BOUNDARY = "#D1D5DB"
TEXT = "#111827"


def hex_to_rgb(value: str) -> tuple[int, int, int]:
    value = value.lstrip("#")
    return tuple(int(value[i : i + 2], 16) for i in (0, 2, 4))


def get_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for path in candidates:
        if Path(path).exists():
            return ImageFont.truetype(path, size)
    return ImageFont.load_default()


def read_dbf(path: Path) -> pd.DataFrame:
    data = path.read_bytes()
    n_records = struct.unpack("<I", data[4:8])[0]
    header_len = struct.unpack("<H", data[8:10])[0]
    record_len = struct.unpack("<H", data[10:12])[0]
    fields = []
    offset = 32
    while data[offset] != 0x0D:
        desc = data[offset : offset + 32]
        name = desc[:11].split(b"\x00", 1)[0].decode("ascii", errors="ignore")
        ftype = chr(desc[11])
        length = desc[16]
        fields.append((name, ftype, length))
        offset += 32
    rows = []
    pos = header_len
    for _ in range(n_records):
        rec = data[pos : pos + record_len]
        pos += record_len
        if not rec or rec[0:1] == b"*":
            continue
        row = {}
        start = 1
        for name, ftype, length in fields:
            raw = rec[start : start + length]
            start += length
            txt = raw.decode("latin1", errors="ignore").strip()
            row[name] = txt
        rows.append(row)
    return pd.DataFrame(rows)


def read_shp_polygons(path: Path) -> list[list[list[tuple[float, float]]]]:
    data = path.read_bytes()
    file_length_words = struct.unpack(">i", data[24:28])[0]
    file_length = file_length_words * 2
    offset = 100
    shapes: list[list[list[tuple[float, float]]]] = []
    while offset < file_length:
        if offset + 8 > len(data):
            break
        content_len_words = struct.unpack(">i", data[offset + 4 : offset + 8])[0]
        content_len = content_len_words * 2
        content_start = offset + 8
        shape_type = struct.unpack("<i", data[content_start : content_start + 4])[0]
        if shape_type not in (5, 15):  # Polygon / PolygonZ
            shapes.append([])
            offset = content_start + content_len
            continue
        num_parts = struct.unpack("<i", data[content_start + 36 : content_start + 40])[0]
        num_points = struct.unpack("<i", data[content_start + 40 : content_start + 44])[0]
        parts_start = content_start + 44
        parts = list(struct.unpack("<" + "i" * num_parts, data[parts_start : parts_start + 4 * num_parts]))
        points_start = parts_start + 4 * num_parts
        points = []
        for i in range(num_points):
            x, y = struct.unpack("<dd", data[points_start + i * 16 : points_start + (i + 1) * 16])
            points.append((x, y))
        part_polys = []
        for idx, start in enumerate(parts):
            end = parts[idx + 1] if idx + 1 < len(parts) else num_points
            part_polys.append(points[start:end])
        shapes.append(part_polys)
        offset = content_start + content_len
    return shapes


def load_lsoa_shapes(lsoa_codes: set[str]) -> dict[str, list[list[tuple[float, float]]]]:
    dbf = read_dbf(LSOA_DBF)
    polygons = read_shp_polygons(LSOA_SHP)
    code_col = "LSOA21CD" if "LSOA21CD" in dbf.columns else dbf.columns[0]
    shape_map = {}
    for code, poly in zip(dbf[code_col], polygons):
        if code in lsoa_codes:
            shape_map[code] = poly
    return shape_map


def classify_values(values: pd.Series, bins: list[float] | None = None) -> list[float]:
    clean = values.replace([np.inf, -np.inf], np.nan).dropna()
    clean = clean[clean > 0]
    if bins is None:
        if clean.empty:
            return [0, 1]
        qs = clean.quantile([0, 0.2, 0.4, 0.6, 0.8, 0.95, 1.0]).tolist()
        bins = sorted(set(round(x, 2) for x in qs))
        if len(bins) < 3:
            bins = [float(clean.min()), float(clean.max())]
    return bins


def value_color(value: float, bins: list[float]) -> tuple[int, int, int]:
    if pd.isna(value) or value <= 0:
        return hex_to_rgb(NO_DATA)
    idx = 0
    for i in range(len(bins) - 1):
        if bins[i] <= value <= bins[i + 1]:
            idx = i
            break
        if value > bins[i + 1]:
            idx = i + 1
    idx = min(idx, len(COLORS) - 1)
    return hex_to_rgb(COLORS[idx])


def draw_choropleth(
    shape_map: dict[str, list[list[tuple[float, float]]]],
    values: pd.Series,
    output_path: Path,
    title: str,
    subtitle: str,
    unit: str,
    bins: list[float] | None = None,
    width: int = 1800,
    height: int = 1400,
) -> None:
    xs, ys = [], []
    for polys in shape_map.values():
        for part in polys:
            xs.extend([p[0] for p in part])
            ys.extend([p[1] for p in part])
    minx, maxx, miny, maxy = min(xs), max(xs), min(ys), max(ys)
    pad = 90
    legend_h = 190
    title_h = 130
    map_w = width - 2 * pad
    map_h = height - title_h - legend_h - pad
    scale = min(map_w / (maxx - minx), map_h / (maxy - miny))
    x0 = (width - (maxx - minx) * scale) / 2
    y0 = title_h + (map_h - (maxy - miny) * scale) / 2

    def transform(pt: tuple[float, float]) -> tuple[float, float]:
        x, y = pt
        return (x0 + (x - minx) * scale, y0 + (maxy - y) * scale)

    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(34, True)
    subtitle_font = get_font(20)
    label_font = get_font(18)
    small_font = get_font(15)

    draw.text((pad, 30), title, fill=hex_to_rgb(TEXT), font=title_font)
    draw.text((pad, 78), subtitle, fill=(75, 85, 99), font=subtitle_font)

    bins = classify_values(values, bins)
    for code, polys in shape_map.items():
        fill = value_color(values.get(code, np.nan), bins)
        for part in polys:
            if len(part) < 3:
                continue
            pts = [transform(p) for p in part]
            draw.polygon(pts, fill=fill, outline=hex_to_rgb(BOUNDARY))

    # Scale bar: 10 km in British National Grid metres.
    bar_m = 10000
    bar_px = bar_m * scale
    sx = pad
    sy = height - legend_h - 25
    draw.line((sx, sy, sx + bar_px, sy), fill=hex_to_rgb(TEXT), width=5)
    draw.line((sx, sy - 8, sx, sy + 8), fill=hex_to_rgb(TEXT), width=3)
    draw.line((sx + bar_px, sy - 8, sx + bar_px, sy + 8), fill=hex_to_rgb(TEXT), width=3)
    draw.text((sx, sy + 12), "10 km", fill=hex_to_rgb(TEXT), font=label_font)

    # Legend
    lx = pad
    ly = height - legend_h + 35
    draw.text((lx, ly - 28), f"Unit: {unit}", fill=hex_to_rgb(TEXT), font=label_font)
    sw, sh = 86, 24
    for i, color in enumerate(COLORS[: max(1, len(bins) - 1)]):
        x = lx + i * (sw + 60)
        draw.rectangle((x, ly, x + sw, ly + sh), fill=hex_to_rgb(color), outline=(156, 163, 175))
        if i < len(bins) - 1:
            label = f"{bins[i]:,.0f}-{bins[i+1]:,.0f}"
        else:
            label = f">{bins[-1]:,.0f}"
        draw.text((x, ly + sh + 7), label, fill=hex_to_rgb(TEXT), font=small_font)
    ndx = lx
    ndy = ly + 72
    draw.rectangle((ndx, ndy, ndx + 45, ndy + 22), fill=hex_to_rgb(NO_DATA), outline=(156, 163, 175))
    draw.text((ndx + 55, ndy), "No mapped value", fill=hex_to_rgb(TEXT), font=small_font)
    draw.text(
        (pad, height - 35),
        "Boundary: LSOA 2021 EW BFC. Projection: British National Grid. Source: LFB incidents, VOA 2023, ONS household size.",
        fill=(75, 85, 99),
        font=small_font,
    )
    img.save(output_path)


def build_integrated_dataset() -> tuple[pd.DataFrame, pd.DataFrame]:
    baseline_cols = [
        "IncidentNumber",
        "PropertyCategory",
        "PropertyType",
        "LSOA21CD",
        "affected_people_proxy_final",
        "population_proxy_method",
        "main_group_final",
        "building_group_final",
        "incident_baseline_disruption_time_sec",
        "incident_year",
    ]
    baseline = pd.read_csv(FINAL_BASELINE, usecols=baseline_cols, dtype={"IncidentNumber": str, "LSOA21CD": str})
    dwelling = baseline[
        (baseline["main_group_final"] == "Dwelling")
        & baseline["incident_year"].astype(str).isin(["2021", "2022", "2023"])
    ].copy()
    dwelling["estimated_affected_population"] = dwelling["affected_people_proxy_final"]
    dwelling["population_model"] = "Dwelling: Census 2021 LSOA average household size"
    dwelling["component"] = "dwelling"

    nonres = pd.read_csv(NONRES_POP, dtype={"IncidentNumber": str, "LSOA21CD": str})
    time = pd.read_csv(
        TIME_PROXY,
        usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"],
        dtype={"IncidentNumber": str},
    )
    nonres = nonres.merge(time, on="IncidentNumber", how="left")
    nonres = nonres[
        nonres["affected_population_estimate_no_time_factor"].notna()
        & nonres["incident_baseline_disruption_time_sec"].notna()
        & nonres["LSOA21CD"].notna()
    ].copy()
    nonres["estimated_affected_population"] = nonres["affected_population_estimate_no_time_factor"]
    nonres["population_proxy_method"] = nonres["population_estimate_method"]
    nonres["main_group_final"] = "Non-dwelling Tier 1"
    nonres["component"] = "non_dwelling_tier1"
    nonres["incident_year"] = nonres["CalYear"].astype(str)
    nonres = nonres.rename(columns={"scope": "source_scope"})

    common = [
        "IncidentNumber",
        "PropertyType",
        "LSOA21CD",
        "estimated_affected_population",
        "population_proxy_method",
        "main_group_final",
        "building_group_final",
        "incident_baseline_disruption_time_sec",
        "incident_year",
        "component",
    ]
    integrated = pd.concat([dwelling[common], nonres[common]], ignore_index=True)
    integrated["person_hours_burden"] = (
        integrated["estimated_affected_population"]
        * integrated["incident_baseline_disruption_time_sec"]
        / 3600
    )
    integrated = integrated.replace([np.inf, -np.inf], np.nan)
    integrated = integrated[
        integrated["estimated_affected_population"].notna()
        & integrated["person_hours_burden"].notna()
        & integrated["LSOA21CD"].notna()
    ].copy()

    lsoa = (
        integrated.groupby("LSOA21CD")
        .agg(
            total_incidents=("IncidentNumber", "size"),
            dwelling_incidents=("component", lambda x: (x == "dwelling").sum()),
            non_dwelling_tier1_incidents=("component", lambda x: (x == "non_dwelling_tier1").sum()),
            total_estimated_affected_people_across_incidents=("estimated_affected_population", "sum"),
            median_estimated_affected_people_per_incident=("estimated_affected_population", "median"),
            total_person_hours_burden=("person_hours_burden", "sum"),
            dwelling_person_hours_burden=(
                "person_hours_burden",
                lambda x: x[integrated.loc[x.index, "component"] == "dwelling"].sum(),
            ),
            non_dwelling_tier1_person_hours_burden=(
                "person_hours_burden",
                lambda x: x[integrated.loc[x.index, "component"] == "non_dwelling_tier1"].sum(),
            ),
        )
        .reset_index()
    )
    return integrated, lsoa


def main() -> None:
    integrated, lsoa = build_integrated_dataset()
    integrated.to_csv(OUT_DIR / "integrated_dwelling_nonres_population_burden_records.csv", index=False)
    lsoa.to_csv(OUT_DIR / "integrated_lsoa_population_burden_summary.csv", index=False)

    shape_map = load_lsoa_shapes(set(lsoa["LSOA21CD"]))
    print(f"Integrated records: {len(integrated):,}")
    print(f"LSOAs with burden: {len(lsoa):,}; mapped shapes: {len(shape_map):,}")

    values_burden = lsoa.set_index("LSOA21CD")["total_person_hours_burden"]
    draw_choropleth(
        shape_map,
        values_burden,
        MAP_DIR / "lsoa_integrated_total_person_hours_burden_2021_2023.png",
        "Integrated Social Disruption Burden by LSOA, 2021-2023",
        "Dwelling household-size proxy + non-dwelling Tier 1 VOA-LSOA population estimate",
        "person-hours, summed over incidents",
    )

    values_pop = lsoa.set_index("LSOA21CD")["median_estimated_affected_people_per_incident"]
    draw_choropleth(
        shape_map,
        values_pop,
        MAP_DIR / "lsoa_median_affected_population_per_incident_2021_2023.png",
        "Median Estimated Affected Population per Incident by LSOA, 2021-2023",
        "Dwelling + non-dwelling Tier 1; no time-of-day population factor",
        "persons per incident",
    )

    values_nonres = lsoa.set_index("LSOA21CD")["non_dwelling_tier1_person_hours_burden"]
    draw_choropleth(
        shape_map,
        values_nonres,
        MAP_DIR / "lsoa_non_dwelling_tier1_person_hours_burden_2021_2023.png",
        "Non-dwelling Tier 1 Social Disruption Burden by LSOA, 2021-2023",
        "VOA-LSOA population estimate × incident baseline disruption time",
        "person-hours, summed over incidents",
    )

    summary = {
        "integrated_records": int(len(integrated)),
        "dwelling_records": int((integrated["component"] == "dwelling").sum()),
        "non_dwelling_tier1_records": int((integrated["component"] == "non_dwelling_tier1").sum()),
        "lsoas": int(len(lsoa)),
        "total_person_hours_burden": float(lsoa["total_person_hours_burden"].sum()),
        "median_lsoa_person_hours_burden": float(lsoa["total_person_hours_burden"].median()),
        "mean_population_per_incident": float(integrated["estimated_affected_population"].mean()),
        "median_population_per_incident": float(integrated["estimated_affected_population"].median()),
    }
    (OUT_DIR / "integrated_burden_mapping_summary.json").write_text(
        json.dumps(summary, indent=2), encoding="utf-8"
    )
    component_summary = (
        integrated.groupby(["component", "building_group_final"])
        .agg(
            incidents=("IncidentNumber", "size"),
            mean_population_per_incident=("estimated_affected_population", "mean"),
            median_population_per_incident=("estimated_affected_population", "median"),
            total_person_hours_burden=("person_hours_burden", "sum"),
        )
        .reset_index()
        .sort_values("total_person_hours_burden", ascending=False)
    )
    component_summary.to_csv(OUT_DIR / "integrated_component_burden_summary.csv", index=False)

    lsoa.sort_values("total_person_hours_burden", ascending=False).head(30).to_csv(
        OUT_DIR / "integrated_top_lsoas_by_person_hours_burden.csv", index=False
    )
    print(json.dumps(summary, indent=2))


if __name__ == "__main__":
    main()
