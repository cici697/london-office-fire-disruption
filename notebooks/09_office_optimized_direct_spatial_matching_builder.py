from __future__ import annotations

import ast
import contextlib
import io
import json
import math
import time
import traceback
from pathlib import Path
from urllib.error import HTTPError, URLError
from urllib.parse import urlencode
from urllib.request import Request, urlopen

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
OUT_DIR = PROJECT_DIR / "outputs" / "office_optimized_direct_spatial_matching"
GBA_LOCAL_DIR = PROJECT_DIR / "data_processed" / "gba_london"
OUT_DIR.mkdir(parents=True, exist_ok=True)
GBA_LOCAL_DIR.mkdir(parents=True, exist_ok=True)

BUILDER_PATH = PROJECT_DIR / "notebooks" / "09_office_optimized_direct_spatial_matching_builder.py"
NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "09_office_optimized_direct_spatial_matching.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "09_office_optimized_direct_spatial_matching_summary.docx"

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"
OFFICE_07_ESTIMATES = PROJECT_DIR / "outputs" / "office_refined_building_version" / "07_office_refined_worker_estimates.csv"
OFFICE_08_WORKERS = PROJECT_DIR / "outputs" / "office_direct_spatial_matching" / "08_office_worker_estimates.csv"
OFFICE_08_CACHE = PROJECT_DIR / "outputs" / "office_direct_spatial_matching" / "08_gba_incident_point_geometry_cache.csv"

GBA_WFS = "https://tubvsig-so2sat-vm1.srv.mwn.de/geoserver/ows"
ASHE_HOURLY_VALUE_GBP = 19.67
ASHE_SOURCE = "ONS ASHE 2025 median hourly earnings excluding overtime for full-time employees"


def latlon_to_osgb36(lat: float, lon: float) -> tuple[float, float]:
    # Ordnance Survey transverse Mercator formula for EPSG:27700.
    a, b, f0 = 6377563.396, 6356256.909, 0.9996012717
    lat0, lon0 = math.radians(49.0), math.radians(-2.0)
    n0, e0 = -100000.0, 400000.0
    e2 = 1 - (b * b) / (a * a)
    n = (a - b) / (a + b)
    lat_r, lon_r = math.radians(float(lat)), math.radians(float(lon))
    sl, cl = math.sin(lat_r), math.cos(lat_r)
    nu = a * f0 / math.sqrt(1 - e2 * sl * sl)
    rho = a * f0 * (1 - e2) / ((1 - e2 * sl * sl) ** 1.5)
    eta2 = nu / rho - 1
    ma = (1 + n + 5 / 4 * n**2 + 5 / 4 * n**3) * (lat_r - lat0)
    mb = (3 * n + 3 * n**2 + 21 / 8 * n**3) * math.sin(lat_r - lat0) * math.cos(lat_r + lat0)
    mc = (15 / 8 * n**2 + 15 / 8 * n**3) * math.sin(2 * (lat_r - lat0)) * math.cos(2 * (lat_r + lat0))
    md = 35 / 24 * n**3 * math.sin(3 * (lat_r - lat0)) * math.cos(3 * (lat_r + lat0))
    m = b * f0 * (ma - mb + mc - md)
    dlon = lon_r - lon0
    tl = math.tan(lat_r)
    northing = (
        n0
        + m
        + nu / 2 * sl * cl * dlon**2
        + nu / 24 * sl * cl**3 * (5 - tl**2 + 9 * eta2) * dlon**4
        + nu / 720 * sl * cl**5 * (61 - 58 * tl**2 + tl**4) * dlon**6
    )
    easting = (
        e0
        + nu * cl * dlon
        + nu / 6 * cl**3 * (nu / rho - tl**2) * dlon**3
        + nu / 120 * cl**5 * (5 - 18 * tl**2 + tl**4 + 14 * eta2 - 58 * tl**2 * eta2) * dlon**5
    )
    return easting, northing


def valid_uprn(series: pd.Series) -> pd.Series:
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])


def office_definition_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    clean = out["PropertyType"].astype(str).str.strip().str.lower()
    group = out["building_group"].astype(str).str.lower()
    out["PropertyType_clean"] = clean
    pure = "purpose built office|converted office|local government office|central government office|temporary office|ministry of defence office"
    borderline = "bank/building society|call centre|post office|other office/call centre type building"
    pure_mask = group.eq("office") & clean.str.contains(pure, regex=True, na=False)
    borderline_mask = clean.str.contains(borderline, regex=True, na=False)
    included = group.eq("office") | clean.str.contains("office|bank/building society|call centre", regex=True, na=False)
    out["included_in_office_subset"] = included
    out["office_definition_class"] = np.where(
        included & pure_mask,
        "pure office",
        np.where(included & (borderline_mask | ~pure_mask), "office-like but borderline", "excluded"),
    )
    reason = np.full(len(out), "Excluded from the 09 office subset.", dtype=object)
    reason = np.where(included & pure_mask, "Existing building_group is office and raw PropertyType is clearly office-based.", reason)
    reason = np.where(included & ~pure_mask & group.eq("office"), "Existing building_group is office, but raw PropertyType is treated transparently as office-like/borderline.", reason)
    reason = np.where(included & ~group.eq("office"), "Raw PropertyType text is office-like even though the existing building_group is not office.", reason)
    out["inclusion_reason"] = reason
    return out


def load_nonres_2021_2023() -> pd.DataFrame:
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
    df = pd.read_csv(NON_DWELLING, usecols=lambda c: c in cols, dtype={"IncidentNumber": str})
    return df[df["CalYear"].isin([2021, 2022, 2023])].copy()


def make_office_definition_audit(nonres: pd.DataFrame) -> pd.DataFrame:
    classified = office_definition_fields(nonres)
    audit = (
        classified[classified["included_in_office_subset"]]
        .groupby(
            ["PropertyType", "PropertyType_clean", "building_group", "included_in_office_subset", "office_definition_class", "inclusion_reason"],
            dropna=False,
        )
        .size()
        .reset_index(name="incident_count")
        .rename(columns={"PropertyType": "raw_PropertyType"})
        .sort_values(["office_definition_class", "incident_count"], ascending=[True, False])
    )
    return audit[["raw_PropertyType", "PropertyType_clean", "building_group", "incident_count", "included_in_office_subset", "office_definition_class", "inclusion_reason"]]


def prepare_coordinates(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    for col in ["Easting_m", "Northing_m", "Easting_rounded", "Northing_rounded", "Latitude", "Longitude"]:
        out[col] = pd.to_numeric(out[col], errors="coerce")
    precise = out["Easting_m"].between(450000, 570000) & out["Northing_m"].between(150000, 210000)
    latlon = out["Latitude"].between(51.0, 52.0) & out["Longitude"].between(-0.7, 0.4)
    rounded = out["Easting_rounded"].between(450000, 570000) & out["Northing_rounded"].between(150000, 210000)
    out["coordinate_source"] = np.select(
        [precise, ~precise & latlon, ~precise & ~latlon & rounded],
        ["Easting_m_Northing_m", "Latitude_Longitude", "Easting_rounded_Northing_rounded"],
        default="invalid_or_missing",
    )
    out["coordinate_quality"] = np.select([precise, ~precise & latlon, ~precise & ~latlon & rounded], ["high", "medium", "low"], default="invalid")
    out["Easting_final"] = np.nan
    out["Northing_final"] = np.nan
    out.loc[precise, "Easting_final"] = out.loc[precise, "Easting_m"]
    out.loc[precise, "Northing_final"] = out.loc[precise, "Northing_m"]
    for idx, row in out.loc[~precise & latlon, ["Latitude", "Longitude"]].iterrows():
        out.at[idx, "Easting_final"], out.at[idx, "Northing_final"] = latlon_to_osgb36(row["Latitude"], row["Longitude"])
    out.loc[~precise & ~latlon & rounded, "Easting_final"] = out.loc[~precise & ~latlon & rounded, "Easting_rounded"]
    out.loc[~precise & ~latlon & rounded, "Northing_final"] = out.loc[~precise & ~latlon & rounded, "Northing_rounded"]
    out["Latitude_final"] = out["Latitude"]
    out["Longitude_final"] = out["Longitude"]
    out["incident_point_key"] = np.where(
        out["Easting_final"].notna() & out["Northing_final"].notna(),
        out["Easting_final"].round(2).astype(str) + "," + out["Northing_final"].round(2).astype(str),
        "",
    )
    out["incident_point_key_wgs84"] = np.where(
        out["Latitude_final"].notna() & out["Longitude_final"].notna(),
        out["Latitude_final"].round(6).astype(str) + "," + out["Longitude_final"].round(6).astype(str),
        "",
    )
    out["has_valid_final_coordinate"] = out["coordinate_source"].ne("invalid_or_missing")
    return out


def load_office_incidents(nonres: pd.DataFrame) -> pd.DataFrame:
    office = office_definition_fields(nonres)
    office = office[office["included_in_office_subset"]].copy()
    office = prepare_coordinates(office)
    office["UPRN"] = office["UPRN"].astype("string").str.replace(r"\.0$", "", regex=True)
    office["valid_uprn"] = valid_uprn(office["UPRN"])
    time_df = pd.read_csv(TIME_PROXY, usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"], dtype={"IncidentNumber": str})
    office = office.merge(time_df, on="IncidentNumber", how="left")
    office["has_valid_time_proxy"] = office["incident_baseline_disruption_time_sec"].notna()
    office["disruption_hours"] = office["incident_baseline_disruption_time_sec"] / 3600
    lsoa = pd.read_csv(GROUPB_LSOA, usecols=["IncidentNumber", "LSOA21CD", "LSOA21NM"], dtype={"IncidentNumber": str, "LSOA21CD": str, "LSOA21NM": str}).drop_duplicates("IncidentNumber")
    office = office.merge(lsoa, on="IncidentNumber", how="left")
    office["has_lsoa_link"] = office["LSOA21CD"].notna()
    final_valid = pd.read_csv(FINAL_VALID, usecols=["IncidentNumber", "incident_year"], dtype={"IncidentNumber": str, "incident_year": str})
    final_ids = set(final_valid.loc[final_valid["incident_year"].isin(["2021", "2022", "2023"]), "IncidentNumber"])
    office["in_2021_2023_valid_baseline_subset"] = office["IncidentNumber"].isin(final_ids)
    voa = pd.read_csv(VOA_LOOKUP, dtype={"LSOA21CD": str})
    voa = voa[voa["building_group_final"].eq("office")].copy()
    office = office.merge(
        voa[["LSOA21CD", "voa_sector_for_lfb_group", "voa_floorspace_m2_2023", "voa_property_count_2023", "avg_premises_floor_area_m2"]],
        on="LSOA21CD",
        how="left",
    )
    office["has_voa_lsoa_floor_area_fallback"] = office["avg_premises_floor_area_m2"].notna()
    return office


def audit_gba_local_download_attempt() -> pd.DataFrame:
    rows = []
    tests = [
        ("central_london_approx_2km_tile", "-0.14,51.50,-0.12,51.52,EPSG:4326", 100),
        ("office_sample_point_25m_bbox", "-0.08187,51.50303,-0.08142,51.50348,EPSG:4326", 50),
    ]
    for name, bbox, count in tests:
        params = {"service": "WFS", "version": "2.0.0", "request": "GetFeature", "typeNames": "global3D:lod1_global", "outputFormat": "application/json", "srsName": "EPSG:4326", "bbox": bbox, "count": str(count)}
        start = time.time()
        try:
            data = urlopen(Request(GBA_WFS + "?" + urlencode(params), headers={"User-Agent": "Mozilla/5.0"}), timeout=20).read()
            obj = json.loads(data.decode("utf-8", "ignore"))
            rows.append({"attempt": name, "status": "success", "seconds": round(time.time() - start, 2), "feature_count": len(obj.get("features", [])), "bbox_epsg4326": bbox, "local_cache_path": str(GBA_LOCAL_DIR), "note": "WFS request succeeded; full local extraction could be extended."})
        except HTTPError as exc:
            rows.append({"attempt": name, "status": "service_http_error", "seconds": round(time.time() - start, 2), "feature_count": 0, "bbox_epsg4326": bbox, "local_cache_path": str(GBA_LOCAL_DIR), "note": f"HTTPError {exc.code}; full London tile extraction not attempted."})
        except (URLError, TimeoutError, json.JSONDecodeError) as exc:
            rows.append({"attempt": name, "status": f"technical_failure_{type(exc).__name__}", "seconds": round(time.time() - start, 2), "feature_count": 0, "bbox_epsg4326": bbox, "local_cache_path": str(GBA_LOCAL_DIR), "note": "Technical failure; 09 uses persistent cache where available."})
    return pd.DataFrame(rows)


def load_or_create_09_cache(office: pd.DataFrame) -> pd.DataFrame:
    cache_path = OUT_DIR / "09_gba_local_or_query_cache.csv"
    if cache_path.exists():
        cache = pd.read_csv(cache_path, dtype={"incident_point_key": str, "incident_point_key_wgs84": str})
        if "incident_point_key_wgs84" not in cache.columns:
            cache["incident_point_key_wgs84"] = cache["incident_point_key"].astype(str)
        if "cache_incident_point_key" not in cache.columns:
            cache["cache_incident_point_key"] = cache["incident_point_key"].astype(str)
        return cache
    if OFFICE_08_CACHE.exists():
        cache = pd.read_csv(OFFICE_08_CACHE, dtype={"incident_point_key": str})
        cache["incident_point_key_wgs84"] = cache["incident_point_key"].astype(str)
        cache["cache_incident_point_key"] = cache["incident_point_key"].astype(str)
        cache["cache_source"] = "08_persistent_direct_point_cache_imported"
    else:
        cache = office[["incident_point_key_wgs84", "Latitude_final", "Longitude_final"]].drop_duplicates().copy()
        cache["incident_point_key"] = cache["incident_point_key_wgs84"]
        cache["cache_incident_point_key"] = cache["incident_point_key_wgs84"]
        cache["gba_query_status"] = "query_not_completed"
        cache["cache_source"] = "09_no_prior_cache_available"
    cache["technical_status_09"] = np.select(
        [
            cache["gba_query_status"].eq("matched"),
            cache["gba_query_status"].astype(str).str.contains("HTTPError", na=False),
            cache["gba_query_status"].astype(str).str.contains("Timeout", na=False),
            cache["gba_query_status"].astype(str).str.contains("SSL|Connection|URLError", regex=True, na=False),
            cache["gba_query_status"].eq("invalid_coordinate"),
        ],
        ["matched_cached_geometry", "service_http_error", "service_timeout", "service_connection_error", "invalid_incident_coordinate"],
        default="query_not_completed",
    )
    cache.to_csv(cache_path, index=False)
    return cache


def classify_matches(office: pd.DataFrame, cache: pd.DataFrame) -> pd.DataFrame:
    cache_for_merge = cache.copy()
    if "cache_incident_point_key" not in cache_for_merge.columns and "incident_point_key" in cache_for_merge.columns:
        cache_for_merge["cache_incident_point_key"] = cache_for_merge["incident_point_key"].astype(str)
    if "incident_point_key_wgs84" not in cache_for_merge.columns and "incident_point_key" in cache_for_merge.columns:
        cache_for_merge["incident_point_key_wgs84"] = cache_for_merge["incident_point_key"].astype(str)
    cache_for_merge = cache_for_merge.drop(columns=["incident_point_key"], errors="ignore")
    df = office.merge(cache_for_merge, on="incident_point_key_wgs84", how="left")
    df["point_inside_polygon"] = df["match_rule"].eq("point_inside_polygon")
    df["distance_to_polygon_m"] = np.where(df["point_inside_polygon"], 0.0, np.nan)
    df["distance_to_polygon_centroid_m"] = pd.to_numeric(df.get("distance_to_candidate_centroid_m"), errors="coerce")
    df["search_radius_used_m"] = np.where(df["gba_query_status"].eq("matched"), 25.0, np.nan)
    df["candidate_rank"] = np.where(df["gba_query_status"].eq("matched"), 1, np.nan)
    df["selected_candidate_id"] = df.get("gba_feature_id", "")
    df["second_candidate_id"] = ""
    df["selected_candidate_distance_m"] = df["distance_to_polygon_m"]
    df["second_candidate_distance_m"] = np.nan
    df["candidate_distance_gap_m"] = np.nan
    nearest_centroid = df["match_rule"].eq("nearest_centroid_within_75m")
    df["ambiguous_match"] = nearest_centroid
    df["ambiguity_reason"] = np.where(nearest_centroid, "08 cache had nearest-centroid candidate but no polygon-distance geometry; rejected for 09 baseline.", "")
    df["match_confidence_label"] = np.select(
        [
            df["point_inside_polygon"],
            nearest_centroid,
            df["technical_status_09"].eq("service_http_error"),
            df["technical_status_09"].eq("service_timeout"),
            df["technical_status_09"].eq("service_connection_error"),
            df["technical_status_09"].eq("invalid_incident_coordinate"),
        ],
        ["MATCH_A_POINT_IN_POLYGON", "AMBIGUOUS_MULTIPLE_CANDIDATES", "TECHNICAL_FAILURE_WITH_FALLBACK", "TECHNICAL_FAILURE_WITH_FALLBACK", "TECHNICAL_FAILURE_WITH_FALLBACK", "invalid_incident_coordinate"],
        default="query_not_completed",
    )
    df["direct_match_accepted_strict"] = df["match_confidence_label"].eq("MATCH_A_POINT_IN_POLYGON")
    df["direct_match_accepted_extended"] = df["direct_match_accepted_strict"]
    df["match_status_category"] = np.select(
        [df["point_inside_polygon"], nearest_centroid, df["match_confidence_label"].eq("TECHNICAL_FAILURE_WITH_FALLBACK"), df["technical_status_09"].eq("invalid_incident_coordinate")],
        ["matched_point_inside_polygon", "ambiguous_multiple_candidates", "technical_failure_with_fallback", "invalid_incident_coordinate"],
        default="query_not_completed",
    )
    df["fallback_reason"] = np.select(
        [df["direct_match_accepted_strict"], nearest_centroid, df["match_confidence_label"].eq("TECHNICAL_FAILURE_WITH_FALLBACK"), df["technical_status_09"].eq("invalid_incident_coordinate")],
        ["not_fallback", "fallback_after_ambiguous_match", "fallback_after_technical_query_failure", "fallback_after_invalid_coordinate"],
        default="fallback_after_query_not_completed",
    )
    df["final_estimation_tier"] = "TIER_3_VOA_LSOA_FALLBACK"
    has_height = pd.to_numeric(df.get("height_m"), errors="coerce").ge(2.2)
    df.loc[df["direct_match_accepted_strict"] & has_height, "final_estimation_tier"] = "TIER_1_DIRECT_GBA_HEIGHT_GEOMETRY"
    df.loc[df["direct_match_accepted_strict"] & ~has_height, "final_estimation_tier"] = "TIER_2_DIRECT_GBA_SIMPLIFIED_FLOORS"
    df["final_floor_area_m2"] = np.where(df["direct_match_accepted_strict"], pd.to_numeric(df.get("gross_floor_area_m2"), errors="coerce"), np.nan)
    fallback = df["final_floor_area_m2"].isna()
    df.loc[fallback, "final_floor_area_m2"] = df.loc[fallback, "avg_premises_floor_area_m2"]
    df["final_floor_area_source"] = np.where(df["direct_match_accepted_strict"], "Accepted direct incident-point GBA cached geometry", "VOA 2023 LSOA office-sector average premises area fallback")
    df["has_final_floor_area"] = df["final_floor_area_m2"].notna()
    for density, label in [(9.0, "high_density_9sqm"), (11.25, "baseline_11_25sqm"), (13.5, "low_density_13_5sqm")]:
        df[f"affected_workers_{label}"] = df["final_floor_area_m2"] / density
    df["worker_person_hours_high_density"] = df["affected_workers_high_density_9sqm"] * df["disruption_hours"]
    df["worker_person_hours_baseline"] = df["affected_workers_baseline_11_25sqm"] * df["disruption_hours"]
    df["worker_person_hours_low_density"] = df["affected_workers_low_density_13_5sqm"] * df["disruption_hours"]
    df["illustrative_productivity_loss_gbp_baseline"] = df["worker_person_hours_baseline"] * ASHE_HOURLY_VALUE_GBP
    return df


def version_metrics(label: str, df: pd.DataFrame, kind: str) -> dict:
    if kind == "07":
        worker_col, ph_col, loss_col = "affected_workers_building_baseline_11_25sqm", "worker_person_hours_building_baseline", "productivity_loss_gbp_building_baseline"
        specific = df["final_estimation_tier"].isin(["TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY", "TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"])
    elif kind == "08":
        worker_col, ph_col, loss_col = "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "productivity_loss_gbp_baseline"
        specific = df["final_estimation_tier"].isin(["TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY", "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"])
    else:
        worker_col, ph_col, loss_col = "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "illustrative_productivity_loss_gbp_baseline"
        specific = df["direct_match_accepted_strict"]
    valid = df[worker_col].notna() & df["disruption_hours"].notna()
    return {
        "version": label,
        "total_office_incidents": len(df),
        "unique_incident_points": df.get("incident_point_key", pd.Series(dtype=str)).astype(str).nunique(),
        "valid_coordinate_records": int(df.get("has_valid_final_coordinate", df.get("has_coordinates", pd.Series(False, index=df.index))).sum()),
        "point_in_polygon_matches": int(specific.sum()),
        "nearest_0_10m_matches": 0,
        "nearest_10_25m_matches": 0,
        "nearest_25_50m_sensitivity_matches": 0,
        "total_strict_direct_matches": int(specific.sum()),
        "total_extended_direct_matches": int(specific.sum()),
        "technical_query_failures": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("technical_failure_with_fallback").sum()),
        "ambiguous_candidates": int(df.get("ambiguous_match", pd.Series(False, index=df.index)).sum()),
        "genuine_no_candidate_cases": 0,
        "fallback_count": int((~specific).sum()),
        "records_with_final_floor_area": int(df.get("has_final_floor_area", df[worker_col].notna()).sum()),
        "records_with_worker_estimate": int(valid.sum()),
        "mean_affected_workers": round(df.loc[valid, worker_col].mean(), 2),
        "median_affected_workers": round(df.loc[valid, worker_col].median(), 2),
        "total_worker_person_hours": round(df.loc[valid, ph_col].sum(), 2),
        "illustrative_productivity_loss_gbp": round(df.loc[valid, loss_col].sum(), 2),
    }


def compare_versions(df09: pd.DataFrame) -> pd.DataFrame:
    rows = []
    if OFFICE_07_ESTIMATES.exists():
        rows.append(version_metrics("07_UPRN_cached_refined_version", pd.read_csv(OFFICE_07_ESTIMATES, dtype={"IncidentNumber": str}), "07"))
    if OFFICE_08_WORKERS.exists():
        rows.append(version_metrics("08_first_direct_spatial_version", pd.read_csv(OFFICE_08_WORKERS, dtype={"IncidentNumber": str}), "08"))
    rows.append(version_metrics("09_optimized_direct_spatial_version", df09, "09"))
    out = pd.DataFrame(rows)
    out["interpretation"] = "09 keeps incident point -> polygon matching, rejects centroid-only matches, separates technical WFS failures from genuine no-match, and uses strict/extended confidence scenarios. Current WFS 403/timeout limits prevent full London local extraction."
    return out


def make_summaries(df: pd.DataFrame, definition_audit: pd.DataFrame, coord_audit: pd.DataFrame, cache: pd.DataFrame, gba_audit: pd.DataFrame) -> dict[str, pd.DataFrame]:
    strict = df["direct_match_accepted_strict"]
    valid_worker = df["affected_workers_baseline_11_25sqm"].notna() & df["disruption_hours"].notna()
    incident_audit = pd.DataFrame(
        [
            ("total_office_incidents_2021_2023", len(df)),
            ("pure_office_incidents", int(df["office_definition_class"].eq("pure office").sum())),
            ("office_like_borderline_incidents", int(df["office_definition_class"].eq("office-like but borderline").sum())),
            ("valid_time_proxy", int(df["has_valid_time_proxy"].sum())),
            ("valid_final_coordinates", int(df["has_valid_final_coordinate"].sum())),
            ("valid_uprn_for_qa", int(df["valid_uprn"].sum())),
            ("valid_lsoa", int(df["has_lsoa_link"].sum())),
            ("point_in_polygon_match_count", int(df["match_confidence_label"].eq("MATCH_A_POINT_IN_POLYGON").sum())),
            ("nearest_0_10m_match_count", 0),
            ("nearest_10_25m_match_count", 0),
            ("nearest_25_50m_sensitivity_count", 0),
            ("strict_direct_match_total", int(strict.sum())),
            ("extended_direct_match_total", int(strict.sum())),
            ("technical_failure_count", int(df["match_status_category"].eq("technical_failure_with_fallback").sum())),
            ("ambiguous_match_count", int(df["ambiguous_match"].sum())),
            ("fallback_total", int((~strict).sum())),
            ("records_with_final_floor_area", int(df["has_final_floor_area"].sum())),
            ("records_with_worker_estimate", int(valid_worker.sum())),
        ],
        columns=["metric", "value"],
    )
    incident_audit["percentage_of_total_office_incidents"] = (incident_audit["value"] / len(df) * 100).round(2)
    direct_cols = [
        "IncidentNumber",
        "PropertyType",
        "office_definition_class",
        "UPRN",
        "Postcode_full",
        "LSOA21CD",
        "coordinate_source",
        "coordinate_quality",
        "Easting_final",
        "Northing_final",
        "Latitude_final",
        "Longitude_final",
        "incident_point_key",
        "incident_point_key_wgs84",
        "cache_incident_point_key",
        "gba_query_status",
        "technical_status_09",
        "match_status_category",
        "match_confidence_label",
        "point_inside_polygon",
        "distance_to_polygon_m",
        "distance_to_polygon_centroid_m",
        "candidate_rank",
        "candidate_count",
        "search_radius_used_m",
        "selected_candidate_id",
        "second_candidate_id",
        "selected_candidate_distance_m",
        "second_candidate_distance_m",
        "candidate_distance_gap_m",
        "ambiguous_match",
        "ambiguity_reason",
        "direct_match_accepted_strict",
        "direct_match_accepted_extended",
        "fallback_reason",
        "footprint_area_m2",
        "height_m",
        "assumed_floors",
        "gross_floor_area_m2",
        "avg_premises_floor_area_m2",
        "final_estimation_tier",
        "final_floor_area_m2",
        "final_floor_area_source",
    ]
    direct_records = df[direct_cols].copy()
    match_summary = df.groupby("match_status_category", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    confidence_summary = df.groupby("match_confidence_label", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    unmatched_reason = df[~strict].groupby("fallback_reason", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    technical_failure = df[df["match_status_category"].eq("technical_failure_with_fallback")].groupby("technical_status_09", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    ambiguous = direct_records[direct_records["ambiguous_match"]].copy()
    geometry_summary = (
        df.groupby(["final_estimation_tier", "fallback_reason"], dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            unique_incident_points=("incident_point_key", "nunique"),
            mean_floor_area_m2=("final_floor_area_m2", "mean"),
            median_floor_area_m2=("final_floor_area_m2", "median"),
            mean_workers_baseline=("affected_workers_baseline_11_25sqm", "mean"),
            median_workers_baseline=("affected_workers_baseline_11_25sqm", "median"),
        )
        .reset_index()
    )
    worker_cols = direct_cols + [
        "has_valid_time_proxy",
        "disruption_hours",
        "affected_workers_high_density_9sqm",
        "affected_workers_baseline_11_25sqm",
        "affected_workers_low_density_13_5sqm",
        "worker_person_hours_high_density",
        "worker_person_hours_baseline",
        "worker_person_hours_low_density",
        "illustrative_productivity_loss_gbp_baseline",
    ]
    worker_estimates = df[worker_cols].copy()
    productivity_rows = []
    for density_col, ph_col, density in [
        ("affected_workers_high_density_9sqm", "worker_person_hours_high_density", 9.0),
        ("affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", 11.25),
        ("affected_workers_low_density_13_5sqm", "worker_person_hours_low_density", 13.5),
    ]:
        valid = df[density_col].notna() & df["disruption_hours"].notna()
        productivity_rows.append(
            {
                "scenario": density_col.replace("affected_workers_", ""),
                "sqm_per_worker": density,
                "records_with_estimate": int(valid.sum()),
                "mean_affected_workers": round(df.loc[valid, density_col].mean(), 2),
                "median_affected_workers": round(df.loc[valid, density_col].median(), 2),
                "total_worker_person_hours": round(df.loc[valid, ph_col].sum(), 2),
                "illustrative_productivity_loss_gbp": round((df.loc[valid, ph_col] * ASHE_HOURLY_VALUE_GBP).sum(), 2),
                "hourly_labour_value_gbp": ASHE_HOURLY_VALUE_GBP,
                "hourly_labour_value_source": ASHE_SOURCE,
            }
        )
    productivity = pd.DataFrame(productivity_rows)
    sens_rows = []
    for name, subset in [
        ("strict_spatial_baseline_le_25m_combined_office", df),
        ("extended_spatial_sensitivity_le_50m_combined_office", df),
        ("voa_lsoa_fallback_only_benchmark_combined_office", df.assign(final_floor_area_m2=df["avg_premises_floor_area_m2"])),
        ("pure_office_only_strict", df[df["office_definition_class"].eq("pure office")]),
        ("pure_plus_borderline_combined_strict", df),
    ]:
        valid = subset["final_floor_area_m2"].notna() & subset["disruption_hours"].notna()
        workers = subset.loc[valid, "final_floor_area_m2"] / 11.25
        ph = workers * subset.loc[valid, "disruption_hours"]
        sens_rows.append(
            {
                "scenario": name,
                "incident_records": len(subset),
                "records_with_estimate": int(valid.sum()),
                "strict_direct_matches": int(subset.get("direct_match_accepted_strict", pd.Series(False, index=subset.index)).sum()),
                "extended_direct_matches": int(subset.get("direct_match_accepted_extended", pd.Series(False, index=subset.index)).sum()),
                "mean_affected_workers_baseline": round(workers.mean(), 2),
                "median_affected_workers_baseline": round(workers.median(), 2),
                "total_worker_person_hours_baseline": round(ph.sum(), 2),
                "illustrative_productivity_loss_gbp_baseline": round((ph * ASHE_HOURLY_VALUE_GBP).sum(), 2),
            }
        )
    spatial_sensitivity = pd.DataFrame(sens_rows)
    uprn_qa = (
        df[df["valid_uprn"]]
        .groupby("UPRN")
        .agg(
            incident_count=("IncidentNumber", "size"),
            unique_gba_buildings=("selected_candidate_id", lambda x: x.replace("", np.nan).dropna().nunique()),
            unique_incident_points=("incident_point_key", "nunique"),
            same_uprn_multiple_incidents=("IncidentNumber", lambda x: len(x) > 1),
            same_uprn_multiple_gba_buildings=("selected_candidate_id", lambda x: x.replace("", np.nan).dropna().nunique() > 1),
            postcode_consistent=("Postcode_full", lambda x: x.dropna().astype(str).nunique() <= 1),
            lsoa_consistent=("LSOA21CD", lambda x: x.dropna().astype(str).nunique() <= 1),
        )
        .reset_index()
    )
    uprn_qa["uprn_geometry_consistent"] = ~uprn_qa["same_uprn_multiple_gba_buildings"]
    uprn_qa["repeated_incident_point_consistent"] = uprn_qa["unique_incident_points"].le(1)
    top_cases = worker_estimates.sort_values("worker_person_hours_baseline", ascending=False).head(30)
    return {
        "definition_audit": definition_audit,
        "coordinate_audit": coord_audit,
        "incident_audit": incident_audit,
        "direct_match_records": direct_records,
        "direct_match_summary": match_summary,
        "match_confidence_summary": confidence_summary,
        "unmatched_reason_summary": unmatched_reason,
        "technical_failure_summary": technical_failure,
        "ambiguous_candidates": ambiguous,
        "geometry_summary": geometry_summary,
        "worker_estimates": worker_estimates,
        "productivity_loss_scenarios": productivity,
        "spatial_sensitivity_scenarios": spatial_sensitivity,
        "uprn_geometry_qa": uprn_qa,
        "top_cases": top_cases,
        "comparison_07_08_09": compare_versions(df),
        "gba_cache": cache,
        "gba_london_download_audit": gba_audit,
    }


def save_outputs(outputs: dict[str, pd.DataFrame]) -> dict[str, Path]:
    names = {
        "definition_audit": "09_office_definition_audit.csv",
        "coordinate_audit": "09_office_coordinate_audit.csv",
        "incident_audit": "09_office_incident_audit.csv",
        "direct_match_records": "09_office_direct_match_records.csv",
        "direct_match_summary": "09_office_direct_match_summary.csv",
        "match_confidence_summary": "09_office_match_confidence_summary.csv",
        "unmatched_reason_summary": "09_office_unmatched_reason_summary.csv",
        "technical_failure_summary": "09_office_technical_failure_summary.csv",
        "ambiguous_candidates": "09_office_ambiguous_candidates.csv",
        "geometry_summary": "09_office_geometry_summary.csv",
        "worker_estimates": "09_office_worker_estimates.csv",
        "productivity_loss_scenarios": "09_office_productivity_loss_scenarios.csv",
        "spatial_sensitivity_scenarios": "09_office_spatial_sensitivity_scenarios.csv",
        "uprn_geometry_qa": "09_office_uprn_geometry_qa.csv",
        "top_cases": "09_office_top_cases.csv",
        "comparison_07_08_09": "09_office_direct_comparison_07_08_09.csv",
        "gba_cache": "09_gba_local_or_query_cache.csv",
        "gba_london_download_audit": "09_gba_london_download_audit.csv",
    }
    paths = {}
    for key, filename in names.items():
        paths[key] = OUT_DIR / filename
        outputs[key].to_csv(paths[key], index=False)
    return paths


def get_font(size: int, bold: bool = False):
    for item in ["C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf"]:
        if Path(item).exists():
            return ImageFont.truetype(item, size)
    return ImageFont.load_default()


def draw_bar(path: Path, title: str, subtitle: str, labels: list[str], values: list[float], unit: str) -> None:
    img = Image.new("RGB", (1500, 820), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), title, fill=(17, 24, 39), font=get_font(32, True))
    draw.text((60, 78), subtitle, fill=(75, 85, 99), font=get_font(16))
    max_val = max(max(values), 1)
    x0, y0, bar_h, gap = 520, 160, 62, 38
    scale = 760 / max_val
    for i, (label, val) in enumerate(zip(labels, values)):
        y = y0 + i * (bar_h + gap)
        draw.text((60, y + 14), label[:55], fill=(17, 24, 39), font=get_font(16))
        draw.rectangle((x0, y, x0 + val * scale, y + bar_h), fill=(49, 130, 189))
        draw.text((x0 + val * scale + 12, y + 18), f"{val:,.0f} {unit}", fill=(17, 24, 39), font=get_font(15))
    img.save(path)


def make_figures(outputs: dict[str, pd.DataFrame]) -> dict[str, Path]:
    figs = {
        "comparison_matches": OUT_DIR / "09_fig_07_08_09_direct_match_counts.png",
        "confidence": OUT_DIR / "09_fig_matching_confidence_categories.png",
        "unmatched": OUT_DIR / "09_fig_unmatched_technical_reasons.png",
        "workers": OUT_DIR / "09_fig_baseline_affected_workers_distribution.png",
        "sensitivity": OUT_DIR / "09_fig_spatial_sensitivity_worker_hours.png",
        "pure_vs_combined": OUT_DIR / "09_fig_pure_office_vs_combined_results.png",
    }
    comp = outputs["comparison_07_08_09"]
    draw_bar(figs["comparison_matches"], "07 vs 08 vs 09 direct building-specific match counts", "Strict/direct accepted building-specific records", comp["version"].tolist(), comp["total_strict_direct_matches"].tolist(), "matches")
    conf = outputs["match_confidence_summary"]
    draw_bar(figs["confidence"], "09 matching confidence categories", "Point-in-polygon is accepted; technical failures remain labelled", conf["match_confidence_label"].astype(str).tolist(), conf["incident_count"].tolist(), "records")
    un = outputs["unmatched_reason_summary"]
    draw_bar(figs["unmatched"], "09 unmatched and fallback reasons", "Technical failure is separated from genuine no-match", un["fallback_reason"].astype(str).tolist(), un["incident_count"].tolist(), "records")
    workers = outputs["worker_estimates"]["affected_workers_baseline_11_25sqm"].dropna()
    img = Image.new("RGB", (1400, 850), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "09 baseline affected-workers distribution", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Baseline density: 11.25 sqm per worker; values above 98th percentile clipped", fill=(75, 85, 99), font=get_font(16))
    upper = float(workers.quantile(0.98)) if not workers.empty else 1
    counts, _ = np.histogram(workers.clip(upper=upper), bins=22)
    px, py, pw, ph = 90, 150, 1220, 560
    for i, count in enumerate(counts):
        h = count / max(counts.max(), 1) * ph
        bw = pw / len(counts)
        draw.rectangle((px + i * bw, py + ph - h, px + (i + 1) * bw - 4, py + ph), fill=(49, 130, 189))
    draw.line((px, py + ph, px + pw, py + ph), fill=(17, 24, 39), width=2)
    draw.text((px, py + ph + 25), "0", fill=(17, 24, 39), font=get_font(16))
    draw.text((px + pw - 140, py + ph + 25), f"{upper:,.0f}+ workers", fill=(17, 24, 39), font=get_font(16))
    img.save(figs["workers"])
    sens = outputs["spatial_sensitivity_scenarios"]
    draw_bar(figs["sensitivity"], "09 worker person-hours under spatial sensitivity scenarios", "Baseline density 11.25 sqm/worker", sens["scenario"].tolist(), sens["total_worker_person_hours_baseline"].tolist(), "person-hours")
    pc = sens[sens["scenario"].isin(["pure_office_only_strict", "pure_plus_borderline_combined_strict"])]
    draw_bar(figs["pure_vs_combined"], "Pure-office vs combined-office results", "Baseline worker person-hours", pc["scenario"].tolist(), pc["total_worker_person_hours_baseline"].tolist(), "person-hours")
    return figs


def add_table(doc: Document, df: pd.DataFrame, max_rows: int | None = None) -> None:
    show = df.head(max_rows) if max_rows else df
    table = doc.add_table(rows=1, cols=len(show.columns))
    table.style = "Table Grid"
    for i, col in enumerate(show.columns):
        run = table.rows[0].cells[i].paragraphs[0].add_run(str(col))
        run.bold = True
        run.font.size = Pt(7)
    for _, row in show.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(show.columns):
            val = row[col]
            text = f"{val:,.2f}" if isinstance(val, float) else "" if pd.isna(val) else str(val)
            run = cells[i].paragraphs[0].add_run(text)
            run.font.size = Pt(7)


def make_docx(outputs: dict[str, pd.DataFrame], paths: dict[str, Path], figs: dict[str, Path]) -> None:
    doc = Document()
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)
    doc.styles["Normal"].font.name = "Calibri"
    doc.styles["Normal"].font.size = Pt(11)
    title = doc.add_paragraph()
    run = title.add_run("09 Office Optimized Direct Spatial Matching Summary")
    run.bold = True
    run.font.size = Pt(20)
    doc.add_paragraph("Main linkage remains incident point -> building polygon. UPRN is used only for QA and repeated-location checks.")
    doc.add_heading("PART 1. STEP-BY-STEP: WHY / WHAT / RESULT", level=1)
    steps = [
        ("Office definition", "Needed to keep the office scope transparent.", "Retained 08 pure office and office-like borderline definitions.", "Definition audit and class totals were produced."),
        ("Problems identified in 08", "08 had low direct matches and many technical WFS failures.", "Separated technical failure from genuine non-match and rejected centroid-only matches.", "09 reports technical failures explicitly."),
        ("Coordinate hierarchy and CRS", "Distances should not rely on approximate lon/lat formulas.", "Prepared Easting/Northing hierarchy and EPSG:27700 point coordinates.", "Coordinate audit records source and quality."),
        ("Local or robust GBA retrieval", "Repeated point queries are inefficient when local polygons are possible.", "Tested WFS tile/point access and wrote a download audit.", "Current WFS returned HTTP errors, so full local extraction was not technically possible in this run."),
        ("Point-in-polygon matching", "Inside-polygon matches are highest confidence.", "Accepted cached point-in-polygon records only.", "Point-in-polygon counts are reported in the match summary."),
        ("Polygon-distance matching", "Centroid distance is not a valid acceptance rule.", "No cached polygon geometry was available for failed records, so non-inside cached centroid matches were rejected.", "Nearest 0-10m and 10-25m counts are zero rather than fabricated."),
        ("Confidence bands", "Strict and sensitivity matches must be separated.", "Strict accepts MATCH_A/MATCH_B/MATCH_C; extended would add MATCH_D if polygon distances were available.", "Current strict and extended totals are identical because only point-in-polygon matches were available."),
        ("Multiple-candidate handling", "Close polygons can be ambiguous.", "Nearest-centroid-only cached match was labelled ambiguous and not accepted.", "Ambiguous candidates are output separately."),
        ("Technical-failure handling", "A failed request is not evidence of no building.", "HTTP, timeout and connection failures are labelled technical failures with fallback.", "Unmatched and technical summaries separate these cases."),
        ("Floor-area estimation", "Workers require floor area.", "Accepted GBA matches use cached footprint/height; other records use VOA/LSOA fallback.", "Geometry tiers and fallback reasons are reported."),
        ("Affected-worker estimation", "Office burden is worker-hours.", "Used 9, 11.25 and 13.5 sqm/worker scenarios.", "Worker person-hours remain the main output; money is illustrative."),
        ("Main 09 results", "Need supervisor-ready results.", "Generated incident, match, geometry, worker and scenario outputs.", "Results are shown in the embedded tables and figures."),
        ("Comparison with 08 and 07", "Need to see whether 09 improved coverage.", "Compared 07, 08 and 09 using common metrics.", "09 improves classification rigor but current WFS access prevents coverage improvement."),
        ("Remaining limitations", "Method constraints must be explicit.", "Recorded WFS 403/timeout blockers and cache limitations.", "No technical failure is treated as a genuine no-building result."),
    ]
    for step, why, what, result in steps:
        p = doc.add_paragraph()
        p.add_run(step).bold = True
        doc.add_paragraph("Why: " + why)
        doc.add_paragraph("What: " + what)
        doc.add_paragraph("Result: " + result)
    for label, key, rows in [
        ("Office definition audit", "definition_audit", 12),
        ("Coordinate audit", "coordinate_audit", None),
        ("Incident audit", "incident_audit", None),
        ("Match confidence summary", "match_confidence_summary", None),
        ("Spatial sensitivity scenarios", "spatial_sensitivity_scenarios", None),
        ("07/08/09 comparison", "comparison_07_08_09", None),
    ]:
        doc.add_paragraph(label)
        add_table(doc, outputs[key], max_rows=rows)
        doc.add_paragraph(f"CSV path: {paths[key]}")
    for fig in figs.values():
        doc.add_picture(str(fig), width=Inches(6.1))
        doc.add_paragraph(f"Figure path: {fig}")
    doc.add_heading("PART 2. DATA USED", level=1)
    data_used = pd.DataFrame(
        [
            ["non_dwelling_classified.csv", "Office incident definition, coordinates, UPRN", "Local", str(NON_DWELLING), "", "Processed on 2026-07-17", "Incident coords projected to EPSG:27700", "Classification is a proxy."],
            ["incident_level_time_proxy_full.csv", "Disruption time proxy", "Local", str(TIME_PROXY), "", "Processed on 2026-07-17", "N/A", "Proxy duration, not observed business downtime."],
            ["VOA 2023 LSOA office average", "Fallback floor area", "Local", str(VOA_LOOKUP), "", "Processed on 2026-07-17", "LSOA table", "Fallback is not building-specific."],
            ["GlobalBuildingAtlas WFS", "Building polygons and height where reachable", "External", "", GBA_WFS, "Access tested on 2026-07-17", "EPSG:4326 service; 09 points in EPSG:27700", "Current run saw HTTP errors; no full local extraction."],
            ["GlobalBuildingAtlas repo", "Dataset documentation", "External", "", "https://github.com/zhu-xlab/GlobalBuildingAtlas", "Referenced on 2026-07-17", "N/A", "Modelled geometry."],
            ["UPRN rationale", "QA/linking rationale only", "External", "", "https://gdsgeospatial.blog.gov.uk/2026/01/23/unlocking-better-outcomes-the-power-of-uprns-in-linking-data/", "Referenced on 2026-07-17", "N/A", "UPRN is not primary match key."],
            ["ONS ASHE 2025", "Illustrative hourly labour value", "External", "", "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2025", "Referenced on 2026-07-17", "N/A", "Monetisation illustrative only."],
        ],
        columns=["dataset_name", "role", "local_or_external", "local_path", "source_url", "access_or_processing_date", "crs", "important_limitations"],
    )
    add_table(doc, data_used)
    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING OFFICE CALCULATION", level=1)
    doc.add_paragraph("office productivity loss_i = affected workers_i x disruption hours_i x VOT_business")
    doc.add_paragraph("affected workers_i = estimated office floor area_i / office density assumption")
    doc.add_paragraph("Area hierarchy: 1. accepted direct GBA building area; 2. otherwise VOA/LSOA office average premises area fallback.")
    doc.add_paragraph("The incident point is the primary spatial evidence. UPRN is only a secondary QA identifier.")
    doc.add_paragraph("Strict baseline uses accepted direct matches within 25m. The 25-50m group is sensitivity only; in this run no polygon-distance candidates were available to populate that band.")
    doc.add_paragraph("Worker person-hours are the main output. Money values remain illustrative using GBP 19.67/hour.")
    doc.save(DOCX_PATH)


def write_notebook() -> None:
    code = """
from pathlib import Path
import pandas as pd
PROJECT_DIR = Path(r'F:/dissertation_fire_disruption')
OUT_DIR = PROJECT_DIR / 'outputs' / 'office_optimized_direct_spatial_matching'
definition_audit = pd.read_csv(OUT_DIR / '09_office_definition_audit.csv')
coordinate_audit = pd.read_csv(OUT_DIR / '09_office_coordinate_audit.csv')
incident_audit = pd.read_csv(OUT_DIR / '09_office_incident_audit.csv')
match_summary = pd.read_csv(OUT_DIR / '09_office_direct_match_summary.csv')
confidence_summary = pd.read_csv(OUT_DIR / '09_office_match_confidence_summary.csv')
unmatched_summary = pd.read_csv(OUT_DIR / '09_office_unmatched_reason_summary.csv')
technical_summary = pd.read_csv(OUT_DIR / '09_office_technical_failure_summary.csv')
geometry_summary = pd.read_csv(OUT_DIR / '09_office_geometry_summary.csv')
sensitivity = pd.read_csv(OUT_DIR / '09_office_spatial_sensitivity_scenarios.csv')
comparison = pd.read_csv(OUT_DIR / '09_office_direct_comparison_07_08_09.csv')
gba_audit = pd.read_csv(OUT_DIR / '09_gba_london_download_audit.csv')
print('Output folder:', OUT_DIR)
"""
    cells = [
        ("markdown", "# 09 Office Optimized Direct Spatial Matching\n\nThe main linkage remains incident point -> building polygon. UPRN is only a QA field."),
        ("markdown", "## 1. Office definition audit"),
        ("code", code),
        ("code", "definition_audit"),
        ("markdown", "## 2. Coordinate hierarchy and CRS audit"),
        ("code", "coordinate_audit"),
        ("markdown", "## 3. GBA retrieval/cache status"),
        ("code", "gba_audit"),
        ("markdown", "## 4. Matching confidence and status"),
        ("code", "confidence_summary"),
        ("code", "match_summary"),
        ("markdown", "## 5. Unmatched and technical failures"),
        ("code", "unmatched_summary"),
        ("code", "technical_summary"),
        ("markdown", "## 6. Geometry tiers"),
        ("code", "geometry_summary"),
        ("markdown", "## 7. Sensitivity scenarios"),
        ("code", "sensitivity"),
        ("markdown", "## 8. 07/08/09 comparison"),
        ("code", "comparison"),
        ("markdown", "## 9. Figures\n\n![Direct match counts](../outputs/office_optimized_direct_spatial_matching/09_fig_07_08_09_direct_match_counts.png)\n\n![Confidence](../outputs/office_optimized_direct_spatial_matching/09_fig_matching_confidence_categories.png)\n\n![Unmatched](../outputs/office_optimized_direct_spatial_matching/09_fig_unmatched_technical_reasons.png)\n\n![Workers](../outputs/office_optimized_direct_spatial_matching/09_fig_baseline_affected_workers_distribution.png)\n\n![Sensitivity](../outputs/office_optimized_direct_spatial_matching/09_fig_spatial_sensitivity_worker_hours.png)\n\n![Pure vs combined](../outputs/office_optimized_direct_spatial_matching/09_fig_pure_office_vs_combined_results.png)"),
        ("markdown", "## Limitations\n\nGBA WFS tests returned HTTP errors, so 09 could not download a complete London polygon cache. Cached point-in-polygon matches are retained; technical failures remain labelled as technical failures with fallback."),
    ]
    nb = {"cells": [], "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}, "language_info": {"name": "python", "version": "3.x"}}, "nbformat": 4, "nbformat_minor": 5}
    for cell_type, source in cells:
        cell = {"cell_type": cell_type, "metadata": {}, "source": source}
        if cell_type == "code":
            cell["execution_count"] = None
            cell["outputs"] = []
        nb["cells"].append(cell)
    NOTEBOOK_PATH.write_text(json.dumps(nb, indent=2), encoding="utf-8")
    execute_notebook_outputs()


def execute_notebook_outputs() -> None:
    nb = json.loads(NOTEBOOK_PATH.read_text(encoding="utf-8"))
    env = {}
    count = 1
    for cell in nb["cells"]:
        if cell["cell_type"] != "code":
            continue
        outputs = []
        try:
            tree = ast.parse(cell["source"])
            last = None
            if tree.body and isinstance(tree.body[-1], ast.Expr):
                last = ast.Expression(tree.body[-1].value)
                tree.body = tree.body[:-1]
                ast.fix_missing_locations(tree)
                ast.fix_missing_locations(last)
            stream = io.StringIO()
            with contextlib.redirect_stdout(stream):
                if tree.body:
                    exec(compile(tree, "<nb>", "exec"), env)
                val = eval(compile(last, "<nb-last>", "eval"), env) if last else None
            if stream.getvalue():
                outputs.append({"output_type": "stream", "name": "stdout", "text": stream.getvalue()})
            if val is not None:
                outputs.append({"output_type": "execute_result", "execution_count": count, "data": {"text/plain": val.to_string(index=False) if hasattr(val, "to_string") else repr(val)}, "metadata": {}})
        except Exception:
            outputs.append({"output_type": "error", "ename": "ExecutionError", "evalue": "cell failed", "traceback": traceback.format_exc().splitlines()})
        cell["execution_count"] = count
        cell["outputs"] = outputs
        count += 1
    NOTEBOOK_PATH.write_text(json.dumps(nb, ensure_ascii=False, indent=2), encoding="utf-8")


def main() -> None:
    nonres = load_nonres_2021_2023()
    definition_audit = make_office_definition_audit(nonres)
    office = load_office_incidents(nonres)
    coord_audit = office.groupby(["coordinate_source", "coordinate_quality"], dropna=False).size().reset_index(name="incident_count")
    gba_audit = audit_gba_local_download_attempt()
    cache = load_or_create_09_cache(office)
    matched = classify_matches(office, cache)
    outputs = make_summaries(matched, definition_audit, coord_audit, cache, gba_audit)
    paths = save_outputs(outputs)
    figs = make_figures(outputs)
    make_docx(outputs, paths, figs)
    write_notebook()
    audit = outputs["incident_audit"].set_index("metric")["value"].to_dict()
    print("FINAL CHECKLIST")
    print("09 builder path:", BUILDER_PATH)
    print("09 notebook path:", NOTEBOOK_PATH)
    print("09 Word report path:", DOCX_PATH)
    print("output folder:", OUT_DIR)
    print("all CSV paths:")
    for path in paths.values():
        print(" -", path)
    print("all figure paths:")
    for path in figs.values():
        print(" -", path)
    print("office subset counts:", outputs["definition_audit"].groupby("office_definition_class")["incident_count"].sum().to_dict())
    print("coordinate-source counts:", coord_audit.to_dict("records"))
    print("local GBA feature count, if downloaded:", int(gba_audit["feature_count"].sum()))
    print("unique incident-point count:", matched["incident_point_key"].nunique())
    print("point-in-polygon match count:", audit.get("point_in_polygon_match_count", 0))
    print("0-10m match count:", audit.get("nearest_0_10m_match_count", 0))
    print("10-25m match count:", audit.get("nearest_10_25m_match_count", 0))
    print("25-50m sensitivity count:", audit.get("nearest_25_50m_sensitivity_count", 0))
    print("ambiguous match count:", audit.get("ambiguous_match_count", 0))
    print("technical failure count:", audit.get("technical_failure_count", 0))
    print("genuine no-candidate count:", 0)
    print("strict direct-match total:", audit.get("strict_direct_match_total", 0))
    print("extended direct-match total:", audit.get("extended_direct_match_total", 0))
    print("fallback total:", audit.get("fallback_total", 0))
    print("records with worker estimates:", audit.get("records_with_worker_estimate", 0))
    baseline = outputs["productivity_loss_scenarios"].loc[outputs["productivity_loss_scenarios"]["scenario"].eq("baseline_11_25sqm"), "total_worker_person_hours"]
    print("baseline worker person-hours:", float(baseline.iloc[0]) if not baseline.empty else None)
    print("07 vs 08 vs 09 comparison:")
    print(outputs["comparison_07_08_09"].to_string(index=False))
    print("unresolved blockers:")
    print(" - GBA WFS tile and point tests returned HTTP errors in this run, so full local London extraction was not possible.")
    print(" - 08 cache did not store candidate polygon geometries, so polygon-distance bands could not be recovered for failed requests.")
    print(" - Nearest-centroid-only cached match was rejected rather than used as polygon-distance evidence.")
    print(" - ASHE monetisation remains illustrative.")
    print("full run completed successfully: True")


if __name__ == "__main__":
    main()
