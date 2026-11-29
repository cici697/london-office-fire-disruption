from __future__ import annotations

import json
import math
import time
from concurrent.futures import ThreadPoolExecutor, as_completed
from pathlib import Path
from urllib.parse import urlencode
from urllib.request import Request, urlopen
from urllib.error import URLError, HTTPError

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt


PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
OUT_DIR = PROJECT_DIR / "outputs" / "office_refined_building_version"
OUT_DIR.mkdir(parents=True, exist_ok=True)

NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "07_office_refined_building_version.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "07_office_refined_building_version_summary.docx"

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"
OFFICE_06_ESTIMATES = PROJECT_DIR / "outputs" / "office_productivity_loss" / "06_office_worker_estimates.csv"
OFFICE_06_SCENARIOS = PROJECT_DIR / "outputs" / "office_productivity_loss" / "06_office_productivity_loss_scenarios.csv"

GBA_WFS = "https://tubvsig-so2sat-vm1.srv.mwn.de/geoserver/ows"
ASHE_HOURLY_VALUE_GBP = 19.67
ASHE_SOURCE = "ONS ASHE 2025 median hourly earnings excluding overtime for full-time employees"
FLOOR_TO_FLOOR_HEIGHT_M = 3.5


def valid_uprn(series: pd.Series) -> pd.Series:
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])


def has_coordinates(df: pd.DataFrame) -> pd.Series:
    return (
        df[["Easting_m", "Northing_m"]].notna().all(axis=1)
        | df[["Latitude", "Longitude"]].notna().all(axis=1)
        | df[["Easting_rounded", "Northing_rounded"]].notna().all(axis=1)
    )


def load_office_incidents() -> pd.DataFrame:
    cols = [
        "IncidentNumber",
        "DateOfCall",
        "CalYear",
        "HourOfCall",
        "IncidentGroup",
        "StopCodeDescription",
        "PropertyCategory",
        "PropertyType",
        "AddressQualifier",
        "Postcode_full",
        "Postcode_district",
        "UPRN",
        "USRN",
        "IncGeo_BoroughName",
        "Easting_m",
        "Northing_m",
        "Easting_rounded",
        "Northing_rounded",
        "Latitude",
        "Longitude",
        "PropertyType_clean",
        "main_group",
        "building_group",
    ]
    nonres = pd.read_csv(NON_DWELLING, usecols=lambda c: c in cols, dtype={"IncidentNumber": str})
    nonres["PropertyType_clean"] = nonres["PropertyType"].astype(str).str.strip().str.lower()
    office_mask = (
        nonres["building_group"].astype(str).str.lower().eq("office")
        | nonres["PropertyType_clean"].str.contains("office|bank/building society|call centre", na=False)
    )
    office = nonres[office_mask & nonres["CalYear"].isin([2021, 2022, 2023])].copy()
    office["UPRN"] = office["UPRN"].astype("string").str.replace(r"\.0$", "", regex=True)
    office["valid_uprn"] = valid_uprn(office["UPRN"])
    office["has_coordinates"] = has_coordinates(office)

    time_df = pd.read_csv(
        TIME_PROXY,
        usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"],
        dtype={"IncidentNumber": str},
    )
    office = office.merge(time_df, on="IncidentNumber", how="left")
    office["has_valid_time_proxy"] = office["incident_baseline_disruption_time_sec"].notna()
    office["disruption_hours"] = office["incident_baseline_disruption_time_sec"] / 3600

    lsoa = pd.read_csv(
        GROUPB_LSOA,
        usecols=["IncidentNumber", "LSOA21CD", "LSOA21NM"],
        dtype={"IncidentNumber": str, "LSOA21CD": str, "LSOA21NM": str},
    ).drop_duplicates("IncidentNumber")
    office = office.merge(lsoa, on="IncidentNumber", how="left")
    office["has_lsoa_link"] = office["LSOA21CD"].notna()

    final_valid = pd.read_csv(
        FINAL_VALID,
        usecols=["IncidentNumber", "incident_year"],
        dtype={"IncidentNumber": str, "incident_year": str},
    )
    final_ids = set(final_valid.loc[final_valid["incident_year"].isin(["2021", "2022", "2023"]), "IncidentNumber"])
    office["in_2021_2023_valid_baseline_subset"] = office["IncidentNumber"].isin(final_ids)

    voa = pd.read_csv(VOA_LOOKUP, dtype={"LSOA21CD": str})
    voa = voa[voa["building_group_final"].eq("office")].copy()
    office = office.merge(
        voa[
            [
                "LSOA21CD",
                "voa_sector_for_lfb_group",
                "voa_floorspace_m2_2023",
                "voa_property_count_2023",
                "avg_premises_floor_area_m2",
            ]
        ],
        on="LSOA21CD",
        how="left",
    )
    office["has_voa_lsoa_floor_area_fallback"] = office["avg_premises_floor_area_m2"].notna()
    return office


def lonlat_to_xy(lon: float, lat: float, lat0: float) -> tuple[float, float]:
    r = 6371008.8
    x = math.radians(lon) * r * math.cos(math.radians(lat0))
    y = math.radians(lat) * r
    return x, y


def ring_area_m2(coords: list[list[float]], lat0: float) -> float:
    if len(coords) < 3:
        return 0.0
    pts = [lonlat_to_xy(float(lon), float(lat), lat0) for lon, lat in coords]
    area = 0.0
    for i in range(len(pts)):
        x1, y1 = pts[i]
        x2, y2 = pts[(i + 1) % len(pts)]
        area += x1 * y2 - x2 * y1
    return abs(area) / 2


def polygon_area_m2(geometry: dict) -> float:
    if not geometry:
        return np.nan
    typ = geometry.get("type")
    coords = geometry.get("coordinates", [])
    all_lats = []
    if typ == "Polygon":
        polys = [coords]
    elif typ == "MultiPolygon":
        polys = coords
    else:
        return np.nan
    for poly in polys:
        for ring in poly:
            all_lats.extend([float(p[1]) for p in ring])
    lat0 = float(np.mean(all_lats)) if all_lats else 51.5
    area = 0.0
    for poly in polys:
        if not poly:
            continue
        outer = ring_area_m2(poly[0], lat0)
        holes = sum(ring_area_m2(r, lat0) for r in poly[1:])
        area += max(0.0, outer - holes)
    return area


def centroid_lonlat(geometry: dict) -> tuple[float, float]:
    pts = []
    typ = geometry.get("type")
    coords = geometry.get("coordinates", [])
    if typ == "Polygon":
        polys = [coords]
    elif typ == "MultiPolygon":
        polys = coords
    else:
        return np.nan, np.nan
    for poly in polys:
        if poly:
            pts.extend(poly[0])
    if not pts:
        return np.nan, np.nan
    return float(np.mean([p[0] for p in pts])), float(np.mean([p[1] for p in pts]))


def point_in_ring(lon: float, lat: float, ring: list[list[float]]) -> bool:
    inside = False
    n = len(ring)
    if n < 3:
        return False
    j = n - 1
    for i in range(n):
        xi, yi = ring[i][0], ring[i][1]
        xj, yj = ring[j][0], ring[j][1]
        intersects = ((yi > lat) != (yj > lat)) and (
            lon < (xj - xi) * (lat - yi) / ((yj - yi) or 1e-12) + xi
        )
        if intersects:
            inside = not inside
        j = i
    return inside


def point_in_geometry(lon: float, lat: float, geometry: dict) -> bool:
    typ = geometry.get("type")
    coords = geometry.get("coordinates", [])
    polys = [coords] if typ == "Polygon" else coords if typ == "MultiPolygon" else []
    for poly in polys:
        if not poly:
            continue
        if point_in_ring(lon, lat, poly[0]) and not any(point_in_ring(lon, lat, hole) for hole in poly[1:]):
            return True
    return False


def distance_m(lon1: float, lat1: float, lon2: float, lat2: float) -> float:
    lat0 = (lat1 + lat2) / 2
    x1, y1 = lonlat_to_xy(lon1, lat1, lat0)
    x2, y2 = lonlat_to_xy(lon2, lat2, lat0)
    return math.hypot(x1 - x2, y1 - y2)


def query_gba_for_point(args: tuple[str, float, float]) -> dict:
    uprn, lat, lon = args
    result = {
        "UPRN": str(uprn),
        "gba_query_status": "not_attempted",
        "geometry_match_tier": "TIER_3_VOA_LSOA_FALLBACK",
        "geometry_source": "",
        "gba_feature_id": "",
        "gba_source": "",
        "candidate_count": 0,
        "footprint_area_m2": np.nan,
        "height_m": np.nan,
        "assumed_floors": np.nan,
        "gross_floor_area_m2": np.nan,
        "match_rule": "",
        "distance_to_candidate_centroid_m": np.nan,
    }
    if pd.isna(lat) or pd.isna(lon) or not (50.5 <= lat <= 52.2 and -1.0 <= lon <= 1.0):
        result["gba_query_status"] = "invalid_coordinate"
        return result

    # Around 45m in latitude; enough to catch normal geocoding offsets without pulling a whole block.
    delta = 0.00042
    params = {
        "service": "WFS",
        "version": "2.0.0",
        "request": "GetFeature",
        "typeNames": "global3D:lod1_global",
        "outputFormat": "application/json",
        "srsName": "EPSG:4326",
        "bbox": f"{lon-delta},{lat-delta},{lon+delta},{lat+delta},EPSG:4326",
        "count": "25",
    }
    url = GBA_WFS + "?" + urlencode(params)
    for attempt in range(1):
        try:
            with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=3) as response:
                obj = json.loads(response.read().decode("utf-8", "ignore"))
            features = obj.get("features", [])
            result["candidate_count"] = len(features)
            if not features:
                result["gba_query_status"] = "no_candidate"
                return result
            candidates = []
            for feature in features:
                geom = feature.get("geometry") or {}
                props = feature.get("properties") or {}
                area = polygon_area_m2(geom)
                if not pd.notna(area) or area < 10:
                    continue
                clon, clat = centroid_lonlat(geom)
                dist = distance_m(lon, lat, clon, clat) if pd.notna(clon) and pd.notna(clat) else np.nan
                inside = point_in_geometry(lon, lat, geom)
                height = pd.to_numeric(props.get("height"), errors="coerce")
                candidates.append(
                    {
                        "feature": feature,
                        "area": area,
                        "height": height,
                        "dist": dist,
                        "inside": inside,
                    }
                )
            if not candidates:
                result["gba_query_status"] = "candidate_geometry_unusable"
                return result
            inside_candidates = [c for c in candidates if c["inside"]]
            if inside_candidates:
                chosen = sorted(inside_candidates, key=lambda c: (c["dist"], c["area"]))[0]
                match_rule = "point_inside_polygon"
            else:
                chosen = sorted(candidates, key=lambda c: c["dist"] if pd.notna(c["dist"]) else 1e9)[0]
                if pd.notna(chosen["dist"]) and chosen["dist"] <= 75:
                    match_rule = "nearest_centroid_within_75m"
                else:
                    result["gba_query_status"] = "nearest_candidate_too_far"
                    result["distance_to_candidate_centroid_m"] = chosen["dist"]
                    return result
            props = chosen["feature"].get("properties") or {}
            height = chosen["height"]
            if pd.notna(height) and height >= 2.2:
                floors = max(1, int(round(float(height) / FLOOR_TO_FLOOR_HEIGHT_M)))
                tier = "TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY"
            else:
                floors = 3
                tier = "TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"
            gross = chosen["area"] * floors
            result.update(
                {
                    "gba_query_status": "matched",
                    "geometry_match_tier": tier,
                    "geometry_source": "GlobalBuildingAtlas WFS lod1_global",
                    "gba_feature_id": str(props.get("id", "")),
                    "gba_source": str(props.get("source", "")),
                    "footprint_area_m2": chosen["area"],
                    "height_m": height,
                    "assumed_floors": floors,
                    "gross_floor_area_m2": gross,
                    "match_rule": match_rule,
                    "distance_to_candidate_centroid_m": chosen["dist"],
                }
            )
            return result
        except (HTTPError, URLError, TimeoutError, json.JSONDecodeError) as exc:
            result["gba_query_status"] = f"query_error_{type(exc).__name__}"
            time.sleep(0.2 + attempt * 0.2)
    return result


def build_geometry_cache(office: pd.DataFrame) -> pd.DataFrame:
    cache_path = OUT_DIR / "07_gba_uprn_geometry_cache.csv"
    unique = (
        office[office["valid_uprn"] & office["Latitude"].notna() & office["Longitude"].notna()]
        .sort_values("UPRN")
        .drop_duplicates("UPRN")
        [["UPRN", "Latitude", "Longitude"]]
        .copy()
    )
    tasks_all = [(str(r.UPRN), float(r.Latitude), float(r.Longitude)) for r in unique.itertuples(index=False)]
    cached = pd.DataFrame()
    if cache_path.exists():
        cached = pd.read_csv(cache_path, dtype={"UPRN": str})
    done_uprns = set(cached["UPRN"].astype(str)) if not cached.empty and "UPRN" in cached.columns else set()
    tasks = [task for task in tasks_all if task[0] not in done_uprns]
    results = cached.to_dict("records") if not cached.empty else []
    print(
        f"GBA geometry cache: {len(done_uprns):,} existing, {len(tasks):,} remaining, {len(tasks_all):,} total unique UPRNs.",
        flush=True,
    )
    max_workers = 14
    batch_size = 280
    completed_new = 0
    for start in range(0, len(tasks), batch_size):
        batch = tasks[start : start + batch_size]
        with ThreadPoolExecutor(max_workers=max_workers) as executor:
            futures = [executor.submit(query_gba_for_point, task) for task in batch]
            for future in as_completed(futures):
                try:
                    results.append(future.result())
                except Exception as exc:
                    results.append(
                        {
                            "UPRN": "",
                            "gba_query_status": f"unhandled_query_error_{type(exc).__name__}",
                            "geometry_match_tier": "",
                            "geometry_source": "",
                            "gba_feature_id": "",
                            "gba_source": "",
                            "candidate_count": 0,
                            "footprint_area_m2": np.nan,
                            "height_m": np.nan,
                            "assumed_floors": np.nan,
                            "gross_floor_area_m2": np.nan,
                            "match_rule": "",
                            "distance_to_candidate_centroid_m": np.nan,
                        }
                    )
                completed_new += 1
                if completed_new % 50 == 0:
                    pd.DataFrame(results).drop_duplicates("UPRN", keep="last").to_csv(cache_path, index=False)
                    print(
                        f"GBA queries completed: {len(done_uprns) + completed_new:,}/{len(tasks_all):,}",
                        flush=True,
                    )
        pd.DataFrame(results).drop_duplicates("UPRN", keep="last").to_csv(cache_path, index=False)
    cache = pd.DataFrame(results)
    cache = cache.drop_duplicates("UPRN", keep="last")
    cache.to_csv(cache_path, index=False)
    return cache


def apply_refined_estimates(office: pd.DataFrame, geometry_cache: pd.DataFrame) -> pd.DataFrame:
    df = office.merge(geometry_cache, on="UPRN", how="left")
    df["final_floor_area_m2"] = df["gross_floor_area_m2"]
    df["final_estimation_tier"] = df["geometry_match_tier"].fillna("TIER_3_VOA_LSOA_FALLBACK")
    fallback = df["final_floor_area_m2"].isna()
    df.loc[fallback, "final_floor_area_m2"] = df.loc[fallback, "avg_premises_floor_area_m2"]
    df.loc[fallback, "final_estimation_tier"] = "TIER_3_VOA_LSOA_FALLBACK"
    df["final_floor_area_source"] = np.where(
        df["final_estimation_tier"].str.startswith("TIER_1") | df["final_estimation_tier"].str.startswith("TIER_2"),
        "GlobalBuildingAtlas building-specific geometry",
        "VOA 2023 LSOA office-sector average premises area",
    )
    df["has_final_floor_area"] = df["final_floor_area_m2"].notna()

    df["affected_workers_building_high_density_9sqm"] = df["final_floor_area_m2"] / 9.0
    df["affected_workers_building_baseline_11_25sqm"] = df["final_floor_area_m2"] / 11.25
    df["affected_workers_building_low_density_13_5sqm"] = df["final_floor_area_m2"] / 13.5
    for label, worker_col in [
        ("high_density", "affected_workers_building_high_density_9sqm"),
        ("baseline", "affected_workers_building_baseline_11_25sqm"),
        ("low_density", "affected_workers_building_low_density_13_5sqm"),
    ]:
        df[f"worker_person_hours_building_{label}"] = df[worker_col] * df["disruption_hours"]
        df[f"productivity_loss_gbp_building_{label}"] = (
            df[f"worker_person_hours_building_{label}"] * ASHE_HOURLY_VALUE_GBP
        )
    return df


def write_outputs(df: pd.DataFrame, geometry_cache: pd.DataFrame) -> dict[str, Path]:
    audit = pd.DataFrame(
        [
            ("total_office_incidents_2021_2023", len(df)),
            ("valid_time_proxy", int(df["has_valid_time_proxy"].sum())),
            ("valid_uprn", int(df["valid_uprn"].sum())),
            ("valid_coordinates", int(df["has_coordinates"].sum())),
            ("valid_lsoa", int(df["has_lsoa_link"].sum())),
            ("valid_final_baseline_inclusion", int(df["in_2021_2023_valid_baseline_subset"].sum())),
            ("gba_tier1_height_geometry_records", int(df["final_estimation_tier"].eq("TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY").sum())),
            ("gba_tier2_footprint_simplified_records", int(df["final_estimation_tier"].eq("TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS").sum())),
            ("voa_lsoa_fallback_records", int(df["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK").sum())),
            ("records_with_final_floor_area", int(df["has_final_floor_area"].sum())),
            ("unique_uprn_geometry_cache_records", int(len(geometry_cache))),
            ("unique_uprn_gba_matched", int(geometry_cache["gba_query_status"].eq("matched").sum())),
        ],
        columns=["metric", "value"],
    )
    audit["percentage_of_total_office_incidents"] = np.where(
        audit["metric"].str.startswith("unique"),
        np.nan,
        (audit["value"] / len(df) * 100).round(2),
    )

    match_summary = pd.DataFrame(
        [
            {
                "step": "Office incidents identified",
                "matched_records": len(df),
                "match_rate_pct": 100.0,
                "note": "Same office identification logic as 06, restricted to 2021-2023.",
            },
            {
                "step": "Valid UPRN",
                "matched_records": int(df["valid_uprn"].sum()),
                "match_rate_pct": round(df["valid_uprn"].mean() * 100, 2),
                "note": "UPRN used to cache building geometry lookup.",
            },
            {
                "step": "GBA Tier 1 building height geometry",
                "matched_records": int(df["final_estimation_tier"].eq("TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY").sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq("TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY").mean() * 100, 2),
                "note": "GlobalBuildingAtlas WFS polygon + height; GFA = footprint x rounded floors.",
            },
            {
                "step": "GBA Tier 2 footprint simplified floors",
                "matched_records": int(df["final_estimation_tier"].eq("TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS").sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq("TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS").mean() * 100, 2),
                "note": "Footprint matched but no usable height; assumes 3 floors.",
            },
            {
                "step": "VOA/LSOA fallback",
                "matched_records": int(df["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK").sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK").mean() * 100, 2),
                "note": "Fallback to 06-style VOA LSOA office average premises floor area.",
            },
            {
                "step": "Final floor area available",
                "matched_records": int(df["has_final_floor_area"].sum()),
                "match_rate_pct": round(df["has_final_floor_area"].mean() * 100, 2),
                "note": "Tier 1, Tier 2, or Tier 3 final usable area.",
            },
        ]
    )

    scenarios = []
    for scenario, worker_col, ph_col, loss_col, density in [
        ("high_density_9sqm_per_worker", "affected_workers_building_high_density_9sqm", "worker_person_hours_building_high_density", "productivity_loss_gbp_building_high_density", 9.0),
        ("baseline_11_25sqm_per_worker", "affected_workers_building_baseline_11_25sqm", "worker_person_hours_building_baseline", "productivity_loss_gbp_building_baseline", 11.25),
        ("low_density_13_5sqm_per_worker", "affected_workers_building_low_density_13_5sqm", "worker_person_hours_building_low_density", "productivity_loss_gbp_building_low_density", 13.5),
    ]:
        valid = df[worker_col].notna() & df["disruption_hours"].notna()
        scenarios.append(
            {
                "scenario": scenario,
                "sqm_per_worker": density,
                "incident_count_with_estimate": int(valid.sum()),
                "mean_affected_workers": round(df.loc[valid, worker_col].mean(), 2),
                "median_affected_workers": round(df.loc[valid, worker_col].median(), 2),
                "total_worker_person_hours": round(df.loc[valid, ph_col].sum(), 2),
                "total_productivity_loss_gbp_ashe_2025": round(df.loc[valid, loss_col].sum(), 2),
                "gba_tier1_records_in_estimate": int((valid & df["final_estimation_tier"].eq("TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY")).sum()),
                "gba_tier2_records_in_estimate": int((valid & df["final_estimation_tier"].eq("TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS")).sum()),
                "voa_fallback_records_in_estimate": int((valid & df["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK")).sum()),
                "hourly_labour_value_gbp": ASHE_HOURLY_VALUE_GBP,
                "hourly_labour_value_source": ASHE_SOURCE,
            }
        )
    scenario_df = pd.DataFrame(scenarios)

    worker_cols = [
        "IncidentNumber",
        "DateOfCall",
        "CalYear",
        "IncidentGroup",
        "StopCodeDescription",
        "PropertyType",
        "UPRN",
        "Postcode_full",
        "Postcode_district",
        "IncGeo_BoroughName",
        "Latitude",
        "Longitude",
        "LSOA21CD",
        "LSOA21NM",
        "valid_uprn",
        "has_coordinates",
        "has_valid_time_proxy",
        "disruption_hours",
        "final_estimation_tier",
        "final_floor_area_source",
        "geometry_source",
        "gba_feature_id",
        "gba_source",
        "match_rule",
        "candidate_count",
        "footprint_area_m2",
        "height_m",
        "assumed_floors",
        "gross_floor_area_m2",
        "avg_premises_floor_area_m2",
        "final_floor_area_m2",
        "affected_workers_building_high_density_9sqm",
        "affected_workers_building_baseline_11_25sqm",
        "affected_workers_building_low_density_13_5sqm",
        "worker_person_hours_building_high_density",
        "worker_person_hours_building_baseline",
        "worker_person_hours_building_low_density",
        "productivity_loss_gbp_building_high_density",
        "productivity_loss_gbp_building_baseline",
        "productivity_loss_gbp_building_low_density",
    ]
    worker_estimates = df[worker_cols].copy()
    top_cases = worker_estimates.sort_values("worker_person_hours_building_baseline", ascending=False).head(30)
    geometry_summary = (
        df.groupby("final_estimation_tier")
        .agg(
            incident_count=("IncidentNumber", "size"),
            unique_uprn=("UPRN", lambda x: x.astype(str).nunique()),
            mean_final_floor_area_m2=("final_floor_area_m2", "mean"),
            median_final_floor_area_m2=("final_floor_area_m2", "median"),
            mean_workers_baseline=("affected_workers_building_baseline_11_25sqm", "mean"),
            median_workers_baseline=("affected_workers_building_baseline_11_25sqm", "median"),
        )
        .reset_index()
    )
    building_candidates = (
        df[df["valid_uprn"]]
        .groupby("UPRN")
        .agg(
            incident_count=("IncidentNumber", "size"),
            property_types=("PropertyType", lambda x: "; ".join(sorted(set(map(str, x)))[:6])),
            postcode_full=("Postcode_full", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            borough=("IncGeo_BoroughName", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            final_estimation_tier=("final_estimation_tier", lambda x: x.mode().iloc[0] if not x.mode().empty else ""),
            footprint_area_m2=("footprint_area_m2", "median"),
            height_m=("height_m", "median"),
            gross_floor_area_m2=("gross_floor_area_m2", "median"),
            final_floor_area_m2=("final_floor_area_m2", "median"),
        )
        .reset_index()
        .sort_values("incident_count", ascending=False)
    )

    comparison = compare_with_06(df)

    paths = {
        "audit": OUT_DIR / "07_office_refined_incident_audit.csv",
        "match_summary": OUT_DIR / "07_office_refined_match_summary.csv",
        "worker_estimates": OUT_DIR / "07_office_refined_worker_estimates.csv",
        "productivity_scenarios": OUT_DIR / "07_office_refined_productivity_loss_scenarios.csv",
        "top_cases": OUT_DIR / "07_office_refined_top_cases.csv",
        "comparison": OUT_DIR / "07_office_refined_vs_06_comparison.csv",
        "building_candidates": OUT_DIR / "07_office_refined_building_candidates.csv",
        "geometry_summary": OUT_DIR / "07_office_refined_geometry_summary.csv",
        "geometry_cache": OUT_DIR / "07_gba_uprn_geometry_cache.csv",
    }
    audit.to_csv(paths["audit"], index=False)
    match_summary.to_csv(paths["match_summary"], index=False)
    worker_estimates.to_csv(paths["worker_estimates"], index=False)
    scenario_df.to_csv(paths["productivity_scenarios"], index=False)
    top_cases.to_csv(paths["top_cases"], index=False)
    comparison.to_csv(paths["comparison"], index=False)
    building_candidates.to_csv(paths["building_candidates"], index=False)
    geometry_summary.to_csv(paths["geometry_summary"], index=False)
    return paths


def compare_with_06(df07: pd.DataFrame) -> pd.DataFrame:
    rows = []
    if OFFICE_06_ESTIMATES.exists():
        df06 = pd.read_csv(OFFICE_06_ESTIMATES, dtype={"IncidentNumber": str})
        valid06 = df06["affected_workers_baseline_11_25sqm"].notna() & df06["disruption_hours"].notna()
        rows.append(
            {
                "version": "06_VOA_LSOA_average",
                "incident_records": len(df06),
                "records_with_worker_estimate": int(valid06.sum()),
                "mean_affected_workers_baseline": round(df06.loc[valid06, "affected_workers_baseline_11_25sqm"].mean(), 2),
                "median_affected_workers_baseline": round(df06.loc[valid06, "affected_workers_baseline_11_25sqm"].median(), 2),
                "total_worker_person_hours_baseline": round(df06.loc[valid06, "worker_person_hours_baseline"].sum(), 2),
                "total_productivity_loss_gbp_baseline": round(df06.loc[valid06, "productivity_loss_gbp_baseline_ashe_2025"].sum(), 2),
                "building_specific_records": 0,
                "voa_fallback_records": int(valid06.sum()),
            }
        )
    valid07 = df07["affected_workers_building_baseline_11_25sqm"].notna() & df07["disruption_hours"].notna()
    building_specific = df07["final_estimation_tier"].isin(
        ["TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY", "TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"]
    )
    rows.append(
        {
            "version": "07_GBA_building_specific_plus_VOA_fallback",
            "incident_records": len(df07),
            "records_with_worker_estimate": int(valid07.sum()),
            "mean_affected_workers_baseline": round(df07.loc[valid07, "affected_workers_building_baseline_11_25sqm"].mean(), 2),
            "median_affected_workers_baseline": round(df07.loc[valid07, "affected_workers_building_baseline_11_25sqm"].median(), 2),
            "total_worker_person_hours_baseline": round(df07.loc[valid07, "worker_person_hours_building_baseline"].sum(), 2),
            "total_productivity_loss_gbp_baseline": round(df07.loc[valid07, "productivity_loss_gbp_building_baseline"].sum(), 2),
            "building_specific_records": int((valid07 & building_specific).sum()),
            "voa_fallback_records": int((valid07 & df07["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK")).sum()),
        }
    )
    return pd.DataFrame(rows)


def get_font(size: int, bold: bool = False):
    for item in [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]:
        if Path(item).exists():
            return ImageFont.truetype(item, size)
    return ImageFont.load_default()


def draw_distribution(df: pd.DataFrame, path: Path) -> None:
    values = df["affected_workers_building_baseline_11_25sqm"].dropna()
    width, height = 1400, 850
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "07 office affected workers distribution", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Refined GBA building-specific area where matched; VOA LSOA fallback otherwise", fill=(75, 85, 99), font=get_font(16))
    px, py, pw, ph = 90, 150, 1220, 560
    if values.empty:
        draw.text((px, py), "No values available", fill=(17, 24, 39), font=get_font(20))
        img.save(path)
        return
    upper = float(values.quantile(0.98))
    counts, _ = np.histogram(values.clip(upper=upper), bins=22)
    max_count = max(counts.max(), 1)
    bw = pw / len(counts)
    for i, count in enumerate(counts):
        h = count / max_count * ph
        draw.rectangle((px + i * bw, py + ph - h, px + (i + 1) * bw - 4, py + ph), fill=(49, 130, 189))
    draw.line((px, py + ph, px + pw, py + ph), fill=(17, 24, 39), width=2)
    draw.line((px, py, px, py + ph), fill=(17, 24, 39), width=2)
    draw.text((px, py + ph + 25), "0", fill=(17, 24, 39), font=get_font(16))
    draw.text((px + pw - 140, py + ph + 25), f"{upper:,.0f}+ workers", fill=(17, 24, 39), font=get_font(16))
    draw.text((60, 760), f"Records with estimate: {len(values):,}. Values above 98th percentile clipped for readability.", fill=(75, 85, 99), font=get_font(16))
    img.save(path)


def draw_tier_chart(df: pd.DataFrame, path: Path) -> None:
    counts = df["final_estimation_tier"].value_counts().reset_index()
    counts.columns = ["tier", "count"]
    width, height = 1600, 820
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "07 office floor-area source by estimation tier", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Building-specific GBA geometry is separated from VOA/LSOA fallback", fill=(75, 85, 99), font=get_font(16))
    max_count = counts["count"].max()
    x0, y0, bar_h, gap = 590, 170, 78, 52
    scale = 790 / max_count
    for i, row in counts.iterrows():
        y = y0 + i * (bar_h + gap)
        label = row["tier"].replace("_", " ")
        draw.text((60, y + 18), label, fill=(17, 24, 39), font=get_font(18))
        draw.rectangle((x0, y, x0 + row["count"] * scale, y + bar_h), fill=(49, 130, 189))
        draw.text((x0 + row["count"] * scale + 14, y + 24), f"{row['count']:,}", fill=(17, 24, 39), font=get_font(18))
    img.save(path)


def draw_06_07_comparison(path: Path, comparison_path: Path) -> None:
    comp = pd.read_csv(comparison_path)
    width, height = 1500, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "06 vs 07 baseline worker person-hours", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "07 replaces matched records with GBA building-specific geometry and retains VOA fallback", fill=(75, 85, 99), font=get_font(16))
    values = comp["total_worker_person_hours_baseline"].tolist()
    max_val = max(values) if values else 1
    labels = comp["version"].tolist()
    x0, y0, bar_h, gap = 500, 180, 90, 80
    scale = 760 / max_val
    for i, (label, val) in enumerate(zip(labels, values)):
        y = y0 + i * (bar_h + gap)
        draw.text((60, y + 22), label.replace("_", " "), fill=(17, 24, 39), font=get_font(18))
        draw.rectangle((x0, y, x0 + val * scale, y + bar_h), fill=(49, 130, 189))
        draw.text((x0 + val * scale + 14, y + 30), f"{val:,.0f} worker-hours", fill=(17, 24, 39), font=get_font(18))
    img.save(path)


def make_figures(df: pd.DataFrame, paths: dict[str, Path]) -> dict[str, Path]:
    figs = {
        "worker_distribution": OUT_DIR / "07_office_refined_worker_distribution.png",
        "tier_chart": OUT_DIR / "07_office_refined_tier_counts.png",
        "comparison_chart": OUT_DIR / "07_office_refined_vs_06_person_hours.png",
    }
    draw_distribution(df, figs["worker_distribution"])
    draw_tier_chart(df, figs["tier_chart"])
    draw_06_07_comparison(figs["comparison_chart"], paths["comparison"])
    return figs


def add_table(doc: Document, df: pd.DataFrame, max_rows: int | None = None) -> None:
    show = df.head(max_rows) if max_rows else df
    table = doc.add_table(rows=1, cols=len(show.columns))
    table.style = "Table Grid"
    for i, col in enumerate(show.columns):
        run = table.rows[0].cells[i].paragraphs[0].add_run(str(col))
        run.bold = True
        run.font.size = Pt(8)
    for _, row in show.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(show.columns):
            value = row[col]
            if isinstance(value, float):
                text = f"{value:,.2f}"
            else:
                text = "" if pd.isna(value) else str(value)
            run = cells[i].paragraphs[0].add_run(text)
            run.font.size = Pt(8)


def make_docx(paths: dict[str, Path], figs: dict[str, Path]) -> None:
    audit = pd.read_csv(paths["audit"])
    match = pd.read_csv(paths["match_summary"])
    scenarios = pd.read_csv(paths["productivity_scenarios"])
    comparison = pd.read_csv(paths["comparison"])
    geom = pd.read_csv(paths["geometry_summary"])
    top = pd.read_csv(paths["top_cases"])

    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)

    doc.add_heading("07 Refined Building-specific Office Productivity-loss Prototype", level=0)
    doc.add_paragraph("Supervisor review summary.")

    doc.add_heading("1. Objective", level=1)
    doc.add_paragraph(
        "This is a refined building-specific office prototype improving on the 06 version. "
        "The aim is to replace the LSOA-average office premises floor-area proxy with GlobalBuildingAtlas building geometry wherever a credible match exists, while retaining a transparent VOA/LSOA fallback for unmatched records."
    )

    doc.add_heading("2. What the 06 version did", level=1)
    doc.add_paragraph(
        "The 06 prototype identified office incidents, linked them to incident-level duration, audited UPRN and coordinates, and estimated affected workers using the VOA 2023 LSOA office-sector average premises floor area. "
        "Its main limitation was that floor area was not building-specific: every office incident in the same LSOA office sector could inherit the same average premises size."
    )

    doc.add_heading("3. What the 07 refined building version changes", level=1)
    doc.add_paragraph(
        "The 07 version queries GlobalBuildingAtlas WFS for each unique office UPRN coordinate, selects an intersecting or nearest building candidate, calculates footprint area from the returned polygon, estimates floors from building height using an assumed 3.5 m floor-to-floor height, and calculates gross floor area. "
        "Records without a usable GlobalBuildingAtlas match retain the 06 VOA/LSOA fallback. The output explicitly labels Tier 1, Tier 2 and Tier 3 records."
    )

    doc.add_heading("4. Data sources actually used", level=1)
    for item in [
        str(NON_DWELLING),
        str(TIME_PROXY),
        str(FINAL_VALID),
        str(GROUPB_LSOA),
        str(VOA_LOOKUP),
        str(OFFICE_06_ESTIMATES),
        "GlobalBuildingAtlas WFS lod1_global: https://tubvsig-so2sat-vm1.srv.mwn.de/geoserver/ows",
        "UPRN rationale: https://gdsgeospatial.blog.gov.uk/2026/01/23/unlocking-better-outcomes-the-power-of-uprns-in-linking-data/",
        "GlobalBuildingAtlas repository: https://github.com/zhu-xlab/GlobalBuildingAtlas",
        "Google Open Buildings was considered but excluded because its public inference area is not London/UK-focused.",
        f"{ASHE_SOURCE}; illustrative hourly value GBP {ASHE_HOURLY_VALUE_GBP:.2f}.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("5. Estimation logic", level=1)
    doc.add_paragraph(
        "Office incidents are identified using the existing office classification plus office-like property type text, restricted to 2021-2023. "
        "UPRN coordinates are queried against GlobalBuildingAtlas. If the point lies inside a returned polygon, that polygon is selected; otherwise the nearest candidate within 75 m is used. "
        "Gross floor area is footprint area multiplied by estimated floors. Affected workers are calculated under 9, 11.25 and 13.5 sqm per worker scenarios. "
        "Worker burden is affected workers multiplied by disruption hours. Productivity loss is presented as an illustrative ASHE-based scenario."
    )

    doc.add_heading("6. Key results", level=1)
    add_table(doc, audit)
    doc.add_paragraph(f"【插入表：07_office_refined_incident_audit.csv，路径：{paths['audit']}】")
    add_table(doc, match)
    doc.add_paragraph(f"【插入表：07_office_refined_match_summary.csv，路径：{paths['match_summary']}】")
    add_table(doc, geom)
    doc.add_paragraph(f"【插入表：07_office_refined_geometry_summary.csv，路径：{paths['geometry_summary']}】")
    add_table(doc, scenarios)
    doc.add_paragraph(f"【插入表：07_office_refined_productivity_loss_scenarios.csv，路径：{paths['productivity_scenarios']}】")
    figure_labels = {
        "worker_distribution": "Figure 1. Distribution of estimated affected office workers per incident",
        "tier_chart": "Figure 2. Floor-area source by estimation tier",
        "comparison_chart": "Figure 3. Baseline worker person-hours, 06 LSOA-average vs 07 refined hybrid",
    }
    for key, fig in figs.items():
        caption = doc.add_paragraph(figure_labels.get(key, fig.name))
        caption.runs[0].bold = True
        if fig.exists():
            doc.add_picture(str(fig), width=Inches(6.1))
        doc.add_paragraph(f"【插入图：{fig.name}，路径：{fig}】")
    add_table(
        doc,
        top[
            [
                "IncidentNumber",
                "PropertyType",
                "UPRN",
                "Postcode_full",
                "final_estimation_tier",
                "final_floor_area_m2",
                "affected_workers_building_baseline_11_25sqm",
                "worker_person_hours_building_baseline",
            ]
        ],
        max_rows=10,
    )
    doc.add_paragraph(f"【插入表：07_office_refined_top_cases.csv，路径：{paths['top_cases']}】")

    doc.add_heading("7. Comparison with the 06 prototype", level=1)
    add_table(doc, comparison)
    doc.add_paragraph(f"【插入表：07_office_refined_vs_06_comparison.csv，路径：{paths['comparison']}】")
    doc.add_paragraph(
        "The 07 version materially improves specificity for the subset of office incidents matched to GlobalBuildingAtlas building geometry. "
        "It does not eliminate fallback cases, so the recommended interpretation is a hybrid refined model: building-specific where geometry is credible, VOA/LSOA fallback elsewhere."
    )

    doc.add_heading("8. Main limitations", level=1)
    for item in [
        "GlobalBuildingAtlas is an external modelled geometry source, not a surveyed property-floor-area record.",
        "Gross floor area is estimated from footprint and modelled height using an assumed 3.5 m floor-to-floor height.",
        "Nearest-candidate matching may be less reliable than point-in-polygon matching where coordinates are offset.",
        "VOA/LSOA fallback remains non-building-specific.",
        "The ASHE monetisation is illustrative and should not be treated as the final valuation basis without supervisor agreement.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("9. Questions to confirm with supervisor", level=1)
    questions = [
        (
            "Q1. Is the refined building-specific office route sufficiently credible to use as a preferred office estimate, even if some records still rely on fallback assumptions?",
            "My current view: yes, if the geometry-matched subset is clearly distinguished from fallback cases.",
        ),
        (
            "Q2. Should the building-specific office route be used only as a case-study/refined sub-model, or should it replace the broader office proxy wherever possible?",
            "My current view: it should replace the broader proxy wherever a credible building-specific estimate exists, while retaining the fallback route for unmatched cases.",
        ),
        (
            "Q3. Is 11.25 sqm per worker still the preferred office baseline density?",
            "My current view: yes, with 9 and 13.5 sqm as sensitivity bounds.",
        ),
        (
            "Q4. Should the main reported result stay at worker person-hours burden for now, with monetisation kept secondary?",
            "My current view: yes, because the building-specific population estimate is the main methodological contribution at this stage.",
        ),
        (
            "Q5. Should this refined office route be extended next to student accommodation or another specific non-dwelling category?",
            "My current view: student accommodation would be a logical next test case, but only if a clear building-capacity proxy can be identified.",
        ),
    ]
    for q, view in questions:
        p = doc.add_paragraph(q)
        p.runs[0].bold = True
        doc.add_paragraph(view)
    doc.save(DOCX_PATH)


def write_notebook() -> None:
    code = r'''
from pathlib import Path
import pandas as pd

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
OUT_DIR = PROJECT_DIR / "outputs" / "office_refined_building_version"

audit = pd.read_csv(OUT_DIR / "07_office_refined_incident_audit.csv")
match_summary = pd.read_csv(OUT_DIR / "07_office_refined_match_summary.csv")
geometry_summary = pd.read_csv(OUT_DIR / "07_office_refined_geometry_summary.csv")
scenarios = pd.read_csv(OUT_DIR / "07_office_refined_productivity_loss_scenarios.csv")
comparison = pd.read_csv(OUT_DIR / "07_office_refined_vs_06_comparison.csv")
worker_estimates = pd.read_csv(OUT_DIR / "07_office_refined_worker_estimates.csv")

print("Output folder:", OUT_DIR)
'''
    cells = [
        {"cell_type": "markdown", "metadata": {}, "source": "# 07 Refined Building-specific Office Version\n\nThis notebook documents the outputs generated by `07_office_refined_building_version_builder.py`. It upgrades the 06 LSOA-average office route by using GlobalBuildingAtlas building geometry wherever matched and retaining VOA/LSOA fallback elsewhere.\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 1. Audit the existing 06 office prototype\n\nThe 06 prototype used office incident identification, time proxy linkage, UPRN diagnostics, and VOA 2023 LSOA office-sector average premises floor area. Its limitation was non-building-specific floor area.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": code},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 2. Identify office incidents again\n\nThe office-only 2021-2023 subset is summarised below.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "audit\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 3. Refined geometry-linkage route\n\nEach unique valid UPRN coordinate was queried against the GlobalBuildingAtlas WFS `lod1_global` layer. The matching rule prefers point-in-polygon and otherwise uses nearest candidate within 75 m. Records without credible geometry remain VOA/LSOA fallback.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "match_summary\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 4. Building-specific floor area\n\nTier 1 uses GBA footprint and height. Tier 2 would use footprint with simplified floors when height is missing. Tier 3 is the VOA/LSOA fallback.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "geometry_summary\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 5-6. Affected workers, worker burden and productivity-loss-ready outputs\n\nAffected workers are estimated using 9, 11.25 and 13.5 sqm per worker. Burden is worker person-hours. Monetisation uses ASHE 2025 GBP 19.67/hour as an illustrative scenario.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "scenarios\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 7. Compare 06 vs 07\n\nThe comparison table shows how the refined geometry route changes coverage and baseline worker person-hours relative to 06.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "comparison\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 8. Supervisor-ready figures\n\n![Worker distribution](../outputs/office_refined_building_version/07_office_refined_worker_distribution.png)\n\n![Tier counts](../outputs/office_refined_building_version/07_office_refined_tier_counts.png)\n\n![06 vs 07](../outputs/office_refined_building_version/07_office_refined_vs_06_person_hours.png)\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Limitations\n\nThe building-specific route relies on GlobalBuildingAtlas modelled building geometry. It is stronger than the 06 LSOA average proxy for matched records, but it is still not a surveyed UPRN floor-area dataset. VOA fallback records remain non-building-specific.\n"},
    ]
    notebook = {
        "cells": cells,
        "metadata": {
            "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
            "language_info": {"name": "python", "version": "3.x"},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    NOTEBOOK_PATH.write_text(json.dumps(notebook, indent=2), encoding="utf-8")


def main() -> None:
    office = load_office_incidents()
    geometry_cache = build_geometry_cache(office)
    refined = apply_refined_estimates(office, geometry_cache)
    paths = write_outputs(refined, geometry_cache)
    figs = make_figures(refined, paths)
    make_docx(paths, figs)
    write_notebook()

    tier_counts = refined["final_estimation_tier"].value_counts().to_dict()
    print("FINAL CHECKLIST")
    print("notebook:", NOTEBOOK_PATH)
    print("word_summary:", DOCX_PATH)
    print("csv_outputs:")
    for path in paths.values():
        print(" -", path)
    print("figure_outputs:")
    for path in figs.values():
        print(" -", path)
    print("records_by_tier:", tier_counts)
    print("unresolved_blockers:")
    print(" - GlobalBuildingAtlas geometry is modelled, not surveyed UPRN floor area.")
    print(" - VOA/LSOA fallback remains for unmatched records.")
    print(" - ASHE monetisation is illustrative and should be confirmed with supervisor.")


if __name__ == "__main__":
    main()
