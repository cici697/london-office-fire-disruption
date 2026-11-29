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
OUT_DIR = PROJECT_DIR / "outputs" / "office_direct_spatial_matching"
OUT_DIR.mkdir(parents=True, exist_ok=True)

NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "08_office_direct_spatial_matching.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "08_office_direct_spatial_matching_summary.docx"

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"
OFFICE_06_ESTIMATES = PROJECT_DIR / "outputs" / "office_productivity_loss" / "06_office_worker_estimates.csv"
OFFICE_06_SCENARIOS = PROJECT_DIR / "outputs" / "office_productivity_loss" / "06_office_productivity_loss_scenarios.csv"
OFFICE_07_ESTIMATES = PROJECT_DIR / "outputs" / "office_refined_building_version" / "07_office_refined_worker_estimates.csv"
OFFICE_07_COMPARISON = PROJECT_DIR / "outputs" / "office_refined_building_version" / "07_office_refined_vs_06_comparison.csv"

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


def office_definition_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    clean = out["PropertyType"].astype(str).str.strip().str.lower()
    group = out["building_group"].astype(str).str.lower()
    out["PropertyType_clean"] = clean
    pure_patterns = [
        "purpose built office",
        "converted office",
        "local government office",
        "central government office",
        "temporary office",
        "ministry of defence office",
    ]
    borderline_patterns = [
        "bank/building society",
        "call centre",
        "post office",
        "other office/call centre type building",
    ]
    pure_mask = group.eq("office") & clean.str.contains("|".join(pure_patterns), regex=True, na=False)
    borderline_mask = clean.str.contains("|".join(borderline_patterns), regex=True, na=False)
    group_office_mask = group.eq("office")
    text_office_like_mask = clean.str.contains("office|bank/building society|call centre", regex=True, na=False)
    included = group_office_mask | text_office_like_mask
    out["included_in_office_subset"] = included
    out["office_definition_class"] = np.where(
        included & pure_mask,
        "pure office",
        np.where(included & (borderline_mask | text_office_like_mask), "office-like but borderline", "excluded"),
    )
    reason = np.full(len(out), "Excluded from the 08 office subset.", dtype=object)
    reason = np.where(
        included & pure_mask,
        "Existing building_group is office and raw PropertyType is clearly office-based.",
        reason,
    )
    reason = np.where(
        included & ~pure_mask & group_office_mask,
        "Existing building_group is office, but raw PropertyType is treated transparently as office-like/borderline.",
        reason,
    )
    reason = np.where(
        included & ~group_office_mask & text_office_like_mask,
        "Raw PropertyType text is office-like even though the existing building_group is not office.",
        reason,
    )
    out["inclusion_reason"] = reason
    return out


def make_office_definition_audit(nonres_2021_2023: pd.DataFrame) -> pd.DataFrame:
    classified = office_definition_fields(nonres_2021_2023)
    audit = (
        classified[classified["included_in_office_subset"]]
        .groupby(
            [
                "PropertyType",
                "PropertyType_clean",
                "building_group",
                "included_in_office_subset",
                "office_definition_class",
                "inclusion_reason",
            ],
            dropna=False,
        )
        .size()
        .reset_index(name="incident_count")
        .rename(columns={"PropertyType": "raw_PropertyType"})
        .sort_values(["office_definition_class", "incident_count"], ascending=[True, False])
    )
    return audit[
        [
            "raw_PropertyType",
            "PropertyType_clean",
            "building_group",
            "incident_count",
            "included_in_office_subset",
            "office_definition_class",
            "inclusion_reason",
        ]
    ]


def add_coordinate_key(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    out["Latitude"] = pd.to_numeric(out["Latitude"], errors="coerce")
    out["Longitude"] = pd.to_numeric(out["Longitude"], errors="coerce")
    out["incident_point_key"] = np.where(
        out["Latitude"].notna() & out["Longitude"].notna(),
        out["Latitude"].round(6).astype(str) + "," + out["Longitude"].round(6).astype(str),
        "",
    )
    return out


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
    nonres = nonres[nonres["CalYear"].isin([2021, 2022, 2023])].copy()
    nonres = office_definition_fields(nonres)
    office = nonres[nonres["included_in_office_subset"]].copy()
    office = add_coordinate_key(office)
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


def load_nonres_2021_2023_for_definition() -> pd.DataFrame:
    cols = ["IncidentNumber", "CalYear", "PropertyType", "PropertyType_clean", "main_group", "building_group"]
    nonres = pd.read_csv(NON_DWELLING, usecols=lambda c: c in cols, dtype={"IncidentNumber": str})
    return nonres[nonres["CalYear"].isin([2021, 2022, 2023])].copy()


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
    point_key, lat, lon = args
    result = {
        "incident_point_key": str(point_key),
        "Latitude_match": lat,
        "Longitude_match": lon,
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
            with urlopen(Request(url, headers={"User-Agent": "Mozilla/5.0"}), timeout=2) as response:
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
                tier = "TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY"
            else:
                floors = 3
                tier = "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"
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
    cache_path = OUT_DIR / "08_gba_incident_point_geometry_cache.csv"
    unique = (
        office[office["incident_point_key"].astype(str).ne("") & office["Latitude"].notna() & office["Longitude"].notna()]
        .sort_values("incident_point_key")
        .drop_duplicates("incident_point_key")
        [["incident_point_key", "Latitude", "Longitude"]]
        .copy()
    )
    tasks_all = [(str(r.incident_point_key), float(r.Latitude), float(r.Longitude)) for r in unique.itertuples(index=False)]
    cached = pd.DataFrame()
    if cache_path.exists():
        cached = pd.read_csv(cache_path, dtype={"incident_point_key": str})
    done_points = (
        set(cached["incident_point_key"].astype(str))
        if not cached.empty and "incident_point_key" in cached.columns
        else set()
    )
    tasks = [task for task in tasks_all if task[0] not in done_points]
    results = cached.to_dict("records") if not cached.empty else []
    print(
        f"GBA direct spatial point cache: {len(done_points):,} existing, {len(tasks):,} remaining, {len(tasks_all):,} total unique incident points.",
        flush=True,
    )
    max_workers = 24
    batch_size = 480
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
                            "incident_point_key": "",
                            "Latitude_match": np.nan,
                            "Longitude_match": np.nan,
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
                    pd.DataFrame(results).drop_duplicates("incident_point_key", keep="last").to_csv(cache_path, index=False)
                    print(
                        f"GBA direct spatial queries completed: {len(done_points) + completed_new:,}/{len(tasks_all):,}",
                        flush=True,
                    )
        pd.DataFrame(results).drop_duplicates("incident_point_key", keep="last").to_csv(cache_path, index=False)
    cache = pd.DataFrame(results)
    cache = cache.drop_duplicates("incident_point_key", keep="last")
    cache.to_csv(cache_path, index=False)
    return cache


def apply_refined_estimates(office: pd.DataFrame, geometry_cache: pd.DataFrame) -> pd.DataFrame:
    df = office.merge(geometry_cache, on="incident_point_key", how="left")
    df["final_floor_area_m2"] = df["gross_floor_area_m2"]
    df["final_estimation_tier"] = df["geometry_match_tier"].fillna("TIER_3_VOA_LSOA_FALLBACK")
    fallback = df["final_floor_area_m2"].isna()
    df.loc[fallback, "final_floor_area_m2"] = df.loc[fallback, "avg_premises_floor_area_m2"]
    df.loc[fallback, "final_estimation_tier"] = "TIER_3_VOA_LSOA_FALLBACK"
    df["final_floor_area_source"] = np.where(
        df["final_estimation_tier"].str.startswith("TIER_1") | df["final_estimation_tier"].str.startswith("TIER_2"),
        "GlobalBuildingAtlas direct incident-point building geometry",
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
    df["affected_workers_high_density_9sqm"] = df["affected_workers_building_high_density_9sqm"]
    df["affected_workers_baseline_11_25sqm"] = df["affected_workers_building_baseline_11_25sqm"]
    df["affected_workers_low_density_13_5sqm"] = df["affected_workers_building_low_density_13_5sqm"]
    df["worker_person_hours_high_density"] = df["worker_person_hours_building_high_density"]
    df["worker_person_hours_baseline"] = df["worker_person_hours_building_baseline"]
    df["worker_person_hours_low_density"] = df["worker_person_hours_building_low_density"]
    df["productivity_loss_gbp_high_density"] = df["productivity_loss_gbp_building_high_density"]
    df["productivity_loss_gbp_baseline"] = df["productivity_loss_gbp_building_baseline"]
    df["productivity_loss_gbp_low_density"] = df["productivity_loss_gbp_building_low_density"]
    return df


def write_outputs(df: pd.DataFrame, geometry_cache: pd.DataFrame, definition_audit: pd.DataFrame) -> dict[str, Path]:
    tier1 = "TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY"
    tier2 = "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"
    tier3 = "TIER_3_VOA_LSOA_FALLBACK"
    audit = pd.DataFrame(
        [
            ("total_office_incidents_2021_2023", len(df)),
            ("valid_time_proxy", int(df["has_valid_time_proxy"].sum())),
            ("valid_uprn", int(df["valid_uprn"].sum())),
            ("valid_coordinates", int(df["has_coordinates"].sum())),
            ("valid_lsoa", int(df["has_lsoa_link"].sum())),
            ("valid_final_baseline_inclusion", int(df["in_2021_2023_valid_baseline_subset"].sum())),
            ("direct_gba_tier1_height_geometry_records", int(df["final_estimation_tier"].eq(tier1).sum())),
            ("direct_gba_tier2_footprint_simplified_records", int(df["final_estimation_tier"].eq(tier2).sum())),
            ("voa_lsoa_fallback_records", int(df["final_estimation_tier"].eq(tier3).sum())),
            ("records_with_final_floor_area", int(df["has_final_floor_area"].sum())),
            ("unique_incident_point_geometry_cache_records", int(len(geometry_cache))),
            ("unique_incident_points_gba_matched", int(geometry_cache["gba_query_status"].eq("matched").sum())),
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
                "note": "08 office definition audit applied, restricted to 2021-2023.",
            },
            {
                "step": "Valid coordinates for primary direct spatial matching",
                "matched_records": int(df["has_coordinates"].sum()),
                "match_rate_pct": round(df["has_coordinates"].mean() * 100, 2),
                "note": "Incident coordinates are the primary route: incident point -> GBA building polygon.",
            },
            {
                "step": "Valid UPRN for QA and repeated-building grouping",
                "matched_records": int(df["valid_uprn"].sum()),
                "match_rate_pct": round(df["valid_uprn"].mean() * 100, 2),
                "note": "UPRN is not the primary match key in 08.",
            },
            {
                "step": "Direct GBA Tier 1 point-to-building height geometry",
                "matched_records": int(df["final_estimation_tier"].eq(tier1).sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq(tier1).mean() * 100, 2),
                "note": "Incident point matched to GBA polygon; GFA = footprint x rounded floors from height.",
            },
            {
                "step": "Direct GBA Tier 2 point-to-building simplified floors",
                "matched_records": int(df["final_estimation_tier"].eq(tier2).sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq(tier2).mean() * 100, 2),
                "note": "Incident point matched to GBA footprint but height missing; assumes 3 floors.",
            },
            {
                "step": "VOA/LSOA fallback",
                "matched_records": int(df["final_estimation_tier"].eq(tier3).sum()),
                "match_rate_pct": round(df["final_estimation_tier"].eq(tier3).mean() * 100, 2),
                "note": "No credible direct GBA geometry match; fallback to VOA 2023 LSOA office average premises floor area.",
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
                "direct_gba_tier1_records_in_estimate": int((valid & df["final_estimation_tier"].eq(tier1)).sum()),
                "direct_gba_tier2_records_in_estimate": int((valid & df["final_estimation_tier"].eq(tier2)).sum()),
                "voa_fallback_records_in_estimate": int((valid & df["final_estimation_tier"].eq(tier3)).sum()),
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
        "incident_point_key",
        "LSOA21CD",
        "LSOA21NM",
        "main_group",
        "building_group",
        "office_definition_class",
        "inclusion_reason",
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
        "affected_workers_high_density_9sqm",
        "affected_workers_baseline_11_25sqm",
        "affected_workers_low_density_13_5sqm",
        "worker_person_hours_high_density",
        "worker_person_hours_baseline",
        "worker_person_hours_low_density",
        "productivity_loss_gbp_high_density",
        "productivity_loss_gbp_baseline",
        "productivity_loss_gbp_low_density",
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
            unique_incident_points=("incident_point_key", lambda x: x.astype(str).nunique()),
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

    unmatched_summary = (
        df[df["final_estimation_tier"].eq(tier3)]
        .groupby(["gba_query_status", "has_voa_lsoa_floor_area_fallback"], dropna=False)
        .size()
        .reset_index(name="incident_count")
        .sort_values("incident_count", ascending=False)
    )

    comparison = compare_with_07(df)

    paths = {
        "definition_audit": OUT_DIR / "08_office_definition_audit.csv",
        "audit": OUT_DIR / "08_office_incident_audit.csv",
        "match_summary": OUT_DIR / "08_office_direct_match_summary.csv",
        "worker_estimates": OUT_DIR / "08_office_worker_estimates.csv",
        "productivity_scenarios": OUT_DIR / "08_office_productivity_loss_scenarios.csv",
        "top_cases": OUT_DIR / "08_office_top_cases.csv",
        "comparison": OUT_DIR / "08_office_direct_vs_07_comparison.csv",
        "grouped_by_uprn": OUT_DIR / "08_office_grouped_by_uprn.csv",
        "unmatched_summary": OUT_DIR / "08_office_unmatched_cases_summary.csv",
        "geometry_summary": OUT_DIR / "08_office_geometry_summary.csv",
        "geometry_cache": OUT_DIR / "08_gba_incident_point_geometry_cache.csv",
    }
    definition_audit.to_csv(paths["definition_audit"], index=False)
    audit.to_csv(paths["audit"], index=False)
    match_summary.to_csv(paths["match_summary"], index=False)
    worker_estimates.to_csv(paths["worker_estimates"], index=False)
    scenario_df.to_csv(paths["productivity_scenarios"], index=False)
    top_cases.to_csv(paths["top_cases"], index=False)
    comparison.to_csv(paths["comparison"], index=False)
    building_candidates.to_csv(paths["grouped_by_uprn"], index=False)
    unmatched_summary.to_csv(paths["unmatched_summary"], index=False)
    geometry_summary.to_csv(paths["geometry_summary"], index=False)
    return paths


def compare_with_07(df08: pd.DataFrame) -> pd.DataFrame:
    rows = []
    if OFFICE_07_ESTIMATES.exists():
        df07 = pd.read_csv(OFFICE_07_ESTIMATES, dtype={"IncidentNumber": str})
        valid07 = df07["affected_workers_building_baseline_11_25sqm"].notna() & df07["disruption_hours"].notna()
        specific07 = df07["final_estimation_tier"].isin(
            ["TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY", "TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"]
        )
        rows.append(
            {
                "version": "07_UPRN_cached_refined_building_version",
                "office_incident_count": len(df07),
                "valid_time_records": int(df07["has_valid_time_proxy"].sum()),
                "valid_coordinate_records": int(df07["has_coordinates"].sum()),
                "records_with_worker_estimate": int(valid07.sum()),
                "building_specific_match_count": int((valid07 & specific07).sum()),
                "fallback_count": int((valid07 & df07["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK")).sum()),
                "mean_affected_workers_baseline": round(df07.loc[valid07, "affected_workers_building_baseline_11_25sqm"].mean(), 2),
                "median_affected_workers_baseline": round(df07.loc[valid07, "affected_workers_building_baseline_11_25sqm"].median(), 2),
                "total_worker_person_hours_baseline": round(df07.loc[valid07, "worker_person_hours_building_baseline"].sum(), 2),
                "illustrative_productivity_loss_gbp_baseline": round(df07.loc[valid07, "productivity_loss_gbp_building_baseline"].sum(), 2),
            }
        )
    valid08 = df08["affected_workers_baseline_11_25sqm"].notna() & df08["disruption_hours"].notna()
    specific08 = df08["final_estimation_tier"].isin(
        ["TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY", "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"]
    )
    rows.append(
        {
            "version": "08_direct_incident_point_spatial_matching",
            "office_incident_count": len(df08),
            "valid_time_records": int(df08["has_valid_time_proxy"].sum()),
            "valid_coordinate_records": int(df08["has_coordinates"].sum()),
            "records_with_worker_estimate": int(valid08.sum()),
            "building_specific_match_count": int((valid08 & specific08).sum()),
            "fallback_count": int((valid08 & df08["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK")).sum()),
            "mean_affected_workers_baseline": round(df08.loc[valid08, "affected_workers_baseline_11_25sqm"].mean(), 2),
            "median_affected_workers_baseline": round(df08.loc[valid08, "affected_workers_baseline_11_25sqm"].median(), 2),
            "total_worker_person_hours_baseline": round(df08.loc[valid08, "worker_person_hours_baseline"].sum(), 2),
            "illustrative_productivity_loss_gbp_baseline": round(df08.loc[valid08, "productivity_loss_gbp_baseline"].sum(), 2),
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
    draw.text((60, 35), "08 office affected workers distribution", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Direct incident-point GBA geometry where matched; VOA LSOA fallback otherwise", fill=(75, 85, 99), font=get_font(16))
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
    draw.text((60, 35), "08 office floor-area source by estimation tier", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Direct spatial GBA geometry is separated from VOA/LSOA fallback", fill=(75, 85, 99), font=get_font(16))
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


def draw_07_08_comparison(path: Path, comparison_path: Path) -> None:
    comp = pd.read_csv(comparison_path)
    width, height = 1500, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "07 vs 08 baseline worker person-hours", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "08 uses incident point -> GBA polygon as the primary matching route", fill=(75, 85, 99), font=get_font(16))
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
        "worker_distribution": OUT_DIR / "08_office_worker_distribution.png",
        "tier_chart": OUT_DIR / "08_office_direct_tier_counts.png",
        "comparison_chart": OUT_DIR / "08_office_direct_vs_07_person_hours.png",
    }
    draw_distribution(df, figs["worker_distribution"])
    draw_tier_chart(df, figs["tier_chart"])
    draw_07_08_comparison(figs["comparison_chart"], paths["comparison"])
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
    definition = pd.read_csv(paths["definition_audit"])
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

    title = doc.add_paragraph()
    run = title.add_run("08 Office Direct Spatial Matching Prototype")
    run.bold = True
    run.font.size = Pt(20)
    doc.add_paragraph(
        "Supervisor review summary. Main route: incident point -> GlobalBuildingAtlas building polygon. "
        "UPRN is retained only for QA, repeated-building grouping and duplicate checks."
    )

    doc.add_heading("PART 1. STEP-BY-STEP: WHY / WHAT / RESULT", level=1)
    steps = [
        ("1. Why office is separated from other non-dwelling categories", "Office is a relatively coherent worker-occupied category. It is cleaner for productivity-loss analysis than mixed non-dwelling categories because affected people can be estimated with an office floor-area-per-worker assumption.", "Office records were separated from the broader non-dwelling table using an auditable definition based on building_group and raw PropertyType.", "The 08 office subset contains the records summarised in the incident audit table."),
        ("2. How the office subset was defined", "The supervisor needs to see exactly which borderline categories were included.", "Pure office records were kept. Office-like but borderline records such as bank/building society and call centre were included but labelled separately.", "The definition audit table records raw PropertyType, building_group, class, reason and count."),
        ("3. Why direct spatial matching is the main method", "The 07 version used UPRN as a practical cache key. The 08 version tests the stronger methodological claim that the alarm point itself can be linked to a building polygon.", "Each incident coordinate was represented as an incident point and queried against GlobalBuildingAtlas polygons.", "The method is now framed as incident point -> building polygon, with UPRN only as a secondary QA variable."),
        ("4. How incident points were matched to polygons", "A building-specific estimate requires a credible building polygon.", "The matching rule prefers point-in-polygon; if no polygon contains the point, it accepts the nearest credible candidate within 75 m.", "Matched records are labelled as direct GBA Tier 1 or Tier 2; unmatched records are labelled as VOA/LSOA fallback."),
        ("5. How floor area was estimated", "Affected workers require a building area denominator.", "For GBA matches, footprint area was calculated from polygon geometry. If height was available, floors were estimated from height divided by 3.5 m. If height was missing, three floors were assumed and labelled as simplified.", "The geometry summary separates building-specific geometry from LSOA fallback."),
        ("6. How affected workers were estimated", "Office productivity loss depends on the number of workers plausibly affected by the alarm.", "Affected workers were estimated using 9, 11.25 and 13.5 sqm per worker. Burden is affected workers multiplied by disruption hours.", "The scenario table gives high-density, baseline and low-density worker person-hours."),
        ("7. What the main results are", "The report needs a concise empirical audit before interpretation.", "The incident audit, match summary, scenario table and top cases were generated as CSV outputs and embedded below.", "The key output is worker person-hours; monetisation is retained as an illustrative ASHE-based sensitivity."),
        ("8. How 08 differs from 07", "This is the core methodological difference requested for supervisor review.", "07 cached/query-grouped by UPRN. 08 caches/query-groups by incident coordinate and uses UPRN only after matching for QA and repeated-building grouping.", "The 08 vs 07 comparison table reports coverage, building-specific counts, fallback counts, affected workers and worker-hours."),
    ]
    for label, why, what, result in steps:
        pstep = doc.add_paragraph()
        pstep.add_run(label).bold = True
        doc.add_paragraph("Why: " + why)
        doc.add_paragraph("What: " + what)
        doc.add_paragraph("Result: " + result)

    doc.add_paragraph("Office definition audit")
    add_table(doc, definition, max_rows=20)
    doc.add_paragraph(f"Table path: {paths['definition_audit']}")
    doc.add_paragraph("Incident audit")
    add_table(doc, audit)
    doc.add_paragraph(f"Table path: {paths['audit']}")
    doc.add_paragraph("Direct match summary")
    add_table(doc, match)
    doc.add_paragraph(f"Table path: {paths['match_summary']}")
    doc.add_paragraph("Geometry summary")
    add_table(doc, geom)
    doc.add_paragraph(f"Table path: {paths['geometry_summary']}")
    doc.add_paragraph("Productivity-loss scenarios")
    add_table(doc, scenarios)
    doc.add_paragraph(f"Table path: {paths['productivity_scenarios']}")
    figure_labels = {
        "worker_distribution": "Figure 1. Distribution of estimated affected office workers per incident",
        "tier_chart": "Figure 2. Floor-area source by 08 direct spatial estimation tier",
        "comparison_chart": "Figure 3. Baseline worker person-hours, 07 vs 08",
    }
    for key, fig in figs.items():
        caption = doc.add_paragraph(figure_labels.get(key, fig.name))
        caption.runs[0].bold = True
        if fig.exists():
            doc.add_picture(str(fig), width=Inches(6.1))
        doc.add_paragraph(f"Figure path: {fig}")
    doc.add_paragraph("Top baseline worker person-hour cases")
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
                "affected_workers_baseline_11_25sqm",
                "worker_person_hours_baseline",
            ]
        ],
        max_rows=10,
    )
    doc.add_paragraph(f"Table path: {paths['top_cases']}")
    doc.add_paragraph("08 vs 07 comparison")
    add_table(doc, comparison)
    doc.add_paragraph(f"Table path: {paths['comparison']}")

    doc.add_heading("PART 2. DATA USED", level=1)
    data_sources = pd.DataFrame(
        [
            ["non_dwelling_classified.csv", "Incident records, PropertyType, building_group, coordinates and UPRN", "Local", str(NON_DWELLING), ""],
            ["incident_level_time_proxy_full.csv", "Incident baseline disruption time in seconds", "Local", str(TIME_PROXY), ""],
            ["final_valid_baseline_analysis_table.csv", "Final valid baseline inclusion check", "Local", str(FINAL_VALID), ""],
            ["groupB_with_workplace_population_proxy.csv", "LSOA linkage for office records", "Local", str(GROUPB_LSOA), ""],
            ["voa_2023_lsoa_sector_avg_floor_area.csv", "VOA 2023 LSOA office-sector fallback floor area", "Local", str(VOA_LOOKUP), ""],
            ["07 office refined outputs", "Comparison baseline against the previous UPRN-cached version", "Local", str(OFFICE_07_ESTIMATES), ""],
            ["GlobalBuildingAtlas WFS lod1_global", "External building polygons and modelled height", "External", "", GBA_WFS],
            ["GlobalBuildingAtlas repository", "Source documentation for GBA dataset", "External", "", "https://github.com/zhu-xlab/GlobalBuildingAtlas"],
            ["UPRN rationale", "Explains UPRN value for QA/linking, not primary 08 matching", "External", "", "https://gdsgeospatial.blog.gov.uk/2026/01/23/unlocking-better-outcomes-the-power-of-uprns-in-linking-data/"],
            ["Google Open Buildings", "Considered but excluded for this London/UK-focused implementation", "External", "", "https://sites.research.google/gr/open-buildings/"],
            ["ONS ASHE 2025", "Illustrative hourly labour value: GBP 19.67 median hourly earnings excluding overtime for full-time employees", "External", "", "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2025"],
        ],
        columns=["dataset_name", "what_it_contributes", "local_or_external", "file_path_if_local", "reference_link_or_source_url"],
    )
    add_table(doc, data_sources)

    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING OFFICE CALCULATION", level=1)
    doc.add_paragraph("Office productivity loss_i = affected workers_i x (incident baseline disruption time_i / 3600) x VOT_business")
    doc.add_paragraph("affected workers_i: estimated workers in the alarm-affected office building. In 08 this comes from direct incident-point GBA building geometry where matched, otherwise VOA 2023 LSOA office-sector fallback floor area.")
    doc.add_paragraph("incident baseline disruption time_i / 3600: the incident-level disruption proxy converted from seconds to hours.")
    doc.add_paragraph("VOT_business: the value attached to one worker-hour. In the current 08 output this is not a final valuation basis; it is an illustrative ASHE-based labour-value sensitivity using GBP 19.67/hour.")
    doc.add_paragraph("Worker-density assumption: the baseline is 11.25 sqm per worker, with 9 and 13.5 sqm per worker retained as sensitivity bounds.")
    doc.add_paragraph("Main result to prioritise at this stage: worker person-hours. The monetary estimate should be presented as secondary unless the supervisor approves the valuation basis.")
    doc.save(DOCX_PATH)

def write_notebook() -> None:
    code = r'''
from pathlib import Path
import pandas as pd

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
OUT_DIR = PROJECT_DIR / "outputs" / "office_direct_spatial_matching"

definition_audit = pd.read_csv(OUT_DIR / "08_office_definition_audit.csv")
audit = pd.read_csv(OUT_DIR / "08_office_incident_audit.csv")
match_summary = pd.read_csv(OUT_DIR / "08_office_direct_match_summary.csv")
geometry_summary = pd.read_csv(OUT_DIR / "08_office_geometry_summary.csv")
scenarios = pd.read_csv(OUT_DIR / "08_office_productivity_loss_scenarios.csv")
comparison = pd.read_csv(OUT_DIR / "08_office_direct_vs_07_comparison.csv")
worker_estimates = pd.read_csv(OUT_DIR / "08_office_worker_estimates.csv")
unmatched_summary = pd.read_csv(OUT_DIR / "08_office_unmatched_cases_summary.csv")

print("Output folder:", OUT_DIR)
'''
    cells = [
        {"cell_type": "markdown", "metadata": {}, "source": "# 08 Office Direct Spatial Matching\n\nThis notebook documents the 08 office version. The primary building linkage is direct spatial matching from incident point to GlobalBuildingAtlas building polygon. UPRN is retained only for QA, repeated-building grouping and duplicate checking.\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 1. Office Definition Audit\n\nThis audit makes the office subset transparent before modelling. Pure office and office-like borderline records are labelled separately.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": code},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "definition_audit\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 2. Office Incident Audit\n\nThe 2021-2023 office subset is rebuilt and audited for time, coordinates, UPRN, LSOA and final valid baseline inclusion.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "audit\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 3. Direct Spatial Matching\n\nEach unique rounded incident point is queried against GlobalBuildingAtlas WFS. Point-in-polygon is preferred; otherwise nearest credible polygon within 75 m is used.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "match_summary\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 4. Floor Area and Geometry Tiers\n\nTier 1 uses direct GBA footprint and height. Tier 2 uses direct GBA footprint with simplified floors. Tier 3 is VOA/LSOA fallback.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "geometry_summary\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 5. Affected Workers, Worker-hours and Illustrative Monetisation\n\nAffected workers are estimated with 9, 11.25 and 13.5 sqm per worker. Worker person-hours are the main burden output. ASHE monetisation is illustrative.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "scenarios\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 6. Compare 08 with 07\n\nThis table compares the previous UPRN-cached 07 version with the direct-spatial 08 version.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "comparison\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 7. Unmatched Cases\n\nThis table explains why some records remain fallback cases.\n"},
        {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": "unmatched_summary\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Section 8. Figures\n\n![Worker distribution](../outputs/office_direct_spatial_matching/08_office_worker_distribution.png)\n\n![Tier counts](../outputs/office_direct_spatial_matching/08_office_direct_tier_counts.png)\n\n![07 vs 08](../outputs/office_direct_spatial_matching/08_office_direct_vs_07_person_hours.png)\n"},
        {"cell_type": "markdown", "metadata": {}, "source": "## Limitations\n\nGlobalBuildingAtlas is modelled geometry rather than surveyed property floor area. External WFS errors or missing matches are retained transparently and fall back to VOA/LSOA where possible. UPRN is used only as a QA and grouping field in 08.\n"},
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
    nonres_for_definition = load_nonres_2021_2023_for_definition()
    definition_audit = make_office_definition_audit(nonres_for_definition)
    office = load_office_incidents()
    geometry_cache = build_geometry_cache(office)
    refined = apply_refined_estimates(office, geometry_cache)
    paths = write_outputs(refined, geometry_cache, definition_audit)
    figs = make_figures(refined, paths)
    make_docx(paths, figs)
    write_notebook()

    specific = refined["final_estimation_tier"].isin([
        "TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY",
        "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS",
    ])
    tier_counts = refined["final_estimation_tier"].value_counts().to_dict()
    comparison = pd.read_csv(paths["comparison"])
    print("FINAL CHECKLIST")
    print("notebook:", NOTEBOOK_PATH)
    print("word_summary:", DOCX_PATH)
    print("csv_outputs:")
    for path in paths.values():
        print(" -", path)
    print("figure_outputs:")
    for path in figs.values():
        print(" -", path)
    print("office_definition_rule:")
    print(" - include existing building_group == office")
    print(" - additionally include raw PropertyType text containing office, bank/building society, or call centre")
    print(" - label pure office vs office-like but borderline in 08_office_definition_audit.csv")
    print("office_definition_audit:", paths["definition_audit"])
    print("building_specific_vs_fallback_counts:", tier_counts)
    print("building_specific_records:", int(specific.sum()))
    print("fallback_records:", int(refined["final_estimation_tier"].eq("TIER_3_VOA_LSOA_FALLBACK").sum()))
    print("key_differences_between_07_and_08:")
    print(comparison.to_string(index=False))
    print("unresolved_blockers:")
    print(" - GlobalBuildingAtlas geometry is modelled, not surveyed UPRN floor area.")
    print(" - External WFS query errors are retained transparently and use VOA/LSOA fallback when available.")
    print(" - VOA/LSOA fallback remains for unmatched records.")
    print(" - ASHE monetisation is illustrative and should be confirmed with supervisor.")


if __name__ == "__main__":
    main()
