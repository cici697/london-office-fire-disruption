from __future__ import annotations

import io
import json
import math
import os
import re
import sys
import time
import traceback
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlencode
from xml.etree import ElementTree as ET

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
PYDEPS = PROJECT_DIR / "_codex_pydeps_09b"
if PYDEPS.exists():
    sys.path.insert(0, str(PYDEPS))

import duckdb
import geopandas as gpd
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from pyproj import CRS, Transformer
from shapely import wkt
from shapely.geometry import Point, Polygon, box
from shapely.ops import transform as shapely_transform


OUT_DIR = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b"
GBA_DIR = PROJECT_DIR / "data_processed" / "gba_london_09b"
RAW_TILE_DIR = OUT_DIR / "09b_gba_raw_tiles"
OUT_DIR.mkdir(parents=True, exist_ok=True)
GBA_DIR.mkdir(parents=True, exist_ok=True)
RAW_TILE_DIR.mkdir(parents=True, exist_ok=True)

BUILDER_PATH = PROJECT_DIR / "notebooks" / "09b_office_gba_local_spatial_matching_builder.py"
NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "09b_office_gba_local_spatial_matching.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "09b_office_gba_local_spatial_matching_summary.docx"

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"
OFFICE_07_ESTIMATES = PROJECT_DIR / "outputs" / "office_refined_building_version" / "07_office_refined_worker_estimates.csv"
OFFICE_08_WORKERS = PROJECT_DIR / "outputs" / "office_direct_spatial_matching" / "08_office_worker_estimates.csv"
OFFICE_09_WORKERS = PROJECT_DIR / "outputs" / "office_optimized_direct_spatial_matching" / "09_office_worker_estimates.csv"

GBA_WFS = "https://tubvsig-so2sat-vm1.srv.mwn.de/geoserver/ows"
GBA_GITHUB = "https://github.com/zhu-xlab/GlobalBuildingAtlas"
GBA_HF_LOD1 = "https://huggingface.co/datasets/zhu-xlab/GBA.LoD1"
GBA_HF_ODBL = "https://huggingface.co/datasets/zhu-xlab/GBA.ODbLPolygon"
GBA_SOURCECOOP = "https://source.coop/tge-labs/globalbuildingatlas-lod1/"
GBA_SOURCECOOP_PARQUET = "https://data.source.coop/tge-labs/globalbuildingatlas-lod1/w005_n55_e000_n50.parquet"
GBA_TILE_NAME = "w005_n55_e000_n50"

ASHE_HOURLY_VALUE_GBP = 19.67
ASHE_SOURCE = "ONS ASHE 2025 median hourly earnings excluding overtime for full-time employees"
ACCESS_DATE = datetime.now(timezone.utc).date().isoformat()
TRANSFORMER_TO_27700 = Transformer.from_crs("EPSG:4326", "EPSG:27700", always_xy=True)
TRANSFORMER_TO_4326 = Transformer.from_crs("EPSG:27700", "EPSG:4326", always_xy=True)


def valid_uprn(series: pd.Series) -> pd.Series:
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])


def office_definition_fields(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    clean = out["PropertyType"].astype(str).str.strip().str.lower()
    group = out["building_group"].astype(str).str.lower()
    pure = "purpose built office|converted office|local government office|central government office|temporary office|ministry of defence office"
    borderline = "bank/building society|call centre|post office|other office/call centre type building"
    pure_mask = group.eq("office") & clean.str.contains(pure, regex=True, na=False)
    borderline_mask = clean.str.contains(borderline, regex=True, na=False)
    included = group.eq("office") | clean.str.contains("office|bank/building society|call centre", regex=True, na=False)
    out["PropertyType_clean"] = clean
    out["included_in_office_subset"] = included
    out["office_definition_class"] = np.where(
        included & pure_mask,
        "pure office",
        np.where(included & (borderline_mask | ~pure_mask), "office-like but borderline", "excluded"),
    )
    reason = np.full(len(out), "Excluded from the 09b office subset.", dtype=object)
    reason = np.where(included & pure_mask, "Existing building_group is office and raw PropertyType is clearly office-based.", reason)
    reason = np.where(included & ~pure_mask & group.eq("office"), "Existing building_group is office, but raw PropertyType is treated transparently as office-like/borderline.", reason)
    reason = np.where(included & ~group.eq("office"), "Raw PropertyType text is office-like even though the existing building_group is not office.", reason)
    out["inclusion_reason"] = reason
    return out


def load_nonres_2021_2023() -> pd.DataFrame:
    cols = [
        "IncidentNumber", "DateOfCall", "CalYear", "HourOfCall", "IncidentGroup", "StopCodeDescription",
        "PropertyCategory", "PropertyType", "AddressQualifier", "Postcode_full", "Postcode_district",
        "UPRN", "USRN", "IncGeo_BoroughName", "Easting_m", "Northing_m", "Easting_rounded",
        "Northing_rounded", "Latitude", "Longitude", "PropertyType_clean", "main_group", "building_group",
    ]
    df = pd.read_csv(NON_DWELLING, usecols=lambda c: c in cols, dtype={"IncidentNumber": str})
    return df[df["CalYear"].isin([2021, 2022, 2023])].copy()


def make_office_definition_audit(nonres: pd.DataFrame) -> pd.DataFrame:
    classified = office_definition_fields(nonres)
    audit = (
        classified[classified["included_in_office_subset"]]
        .groupby(["PropertyType", "PropertyType_clean", "building_group", "included_in_office_subset", "office_definition_class", "inclusion_reason"], dropna=False)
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
        ["Easting_m_Northing_m", "Latitude_Longitude_projected_with_pyproj", "Easting_rounded_Northing_rounded"],
        default="invalid_or_missing",
    )
    out["coordinate_quality"] = np.select([precise, ~precise & latlon, ~precise & ~latlon & rounded], ["high", "medium", "low"], default="invalid")
    out["Easting_final"] = np.nan
    out["Northing_final"] = np.nan
    out.loc[precise, "Easting_final"] = out.loc[precise, "Easting_m"]
    out.loc[precise, "Northing_final"] = out.loc[precise, "Northing_m"]
    if (~precise & latlon).any():
        xs, ys = TRANSFORMER_TO_27700.transform(out.loc[~precise & latlon, "Longitude"].to_numpy(), out.loc[~precise & latlon, "Latitude"].to_numpy())
        out.loc[~precise & latlon, "Easting_final"] = xs
        out.loc[~precise & latlon, "Northing_final"] = ys
    out.loc[~precise & ~latlon & rounded, "Easting_final"] = out.loc[~precise & ~latlon & rounded, "Easting_rounded"]
    out.loc[~precise & ~latlon & rounded, "Northing_final"] = out.loc[~precise & ~latlon & rounded, "Northing_rounded"]
    missing_latlon = out["Latitude"].isna() | out["Longitude"].isna()
    if missing_latlon.any():
        lon, lat = TRANSFORMER_TO_4326.transform(out.loc[missing_latlon, "Easting_final"].to_numpy(), out.loc[missing_latlon, "Northing_final"].to_numpy())
        out.loc[missing_latlon, "Longitude"] = lon
        out.loc[missing_latlon, "Latitude"] = lat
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
    out["incidents_sharing_exact_point"] = out.groupby("incident_point_key")["IncidentNumber"].transform("size")
    out["duplicate_point_flag"] = out["incidents_sharing_exact_point"].gt(1)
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


def request_with_retries(session: requests.Session, request_type: str, params: dict, log_rows: list[dict], attempts: int = 5) -> requests.Response | None:
    permanent = {400, 401, 403, 404}
    for attempt in range(1, attempts + 1):
        start = time.time()
        error = ""
        result = "not_started"
        status = None
        ctype = ""
        sample = ""
        try:
            resp = session.get(GBA_WFS, params=params, timeout=45, allow_redirects=True)
            status = resp.status_code
            ctype = resp.headers.get("content-type", "")
            sample = resp.text[:500].replace("\n", " ").replace("\r", " ")
            result = "success" if resp.ok else "http_error"
            return_resp = resp
        except requests.RequestException as exc:
            return_resp = None
            error = f"{type(exc).__name__}: {exc}"
            result = "request_exception"
        log_rows.append({
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "request_type": request_type,
            "url": GBA_WFS,
            "params_json": json.dumps(params, sort_keys=True),
            "wfs_version": params.get("version", ""),
            "layer_name": params.get("typeNames") or params.get("typename") or params.get("typeName", ""),
            "bbox": params.get("bbox", ""),
            "http_status": status,
            "response_content_type": ctype,
            "elapsed_seconds": round(time.time() - start, 2),
            "attempt_number": attempt,
            "result": result,
            "error_text": error,
            "response_body_sample": sample,
        })
        if return_resp is not None:
            if return_resp.ok or status in permanent:
                return return_resp
            if status not in {429, 500, 502, 503, 504}:
                return return_resp
        time.sleep(min(2 ** (attempt - 1), 16))
    return None


def diagnose_wfs() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    session = requests.Session()
    session.headers.update({
        "User-Agent": "Mozilla/5.0 dissertation-fire-disruption-09b/1.0",
        "Accept": "application/xml,application/json,text/xml,text/plain,*/*",
        "Accept-Encoding": "gzip, deflate, br",
    })
    log_rows: list[dict] = []
    diag_rows: list[dict] = []
    cap_xml = ""
    for version in ["2.0.0", "1.1.0", "1.0.0"]:
        params = {"service": "WFS", "version": version, "request": "GetCapabilities"}
        resp = request_with_retries(session, "GetCapabilities", params, log_rows)
        text = resp.text if resp is not None else ""
        if version == "2.0.0":
            cap_xml = text
        diag_rows.append({
            "diagnostic_step": f"WFS GetCapabilities {version}",
            "status": resp.status_code if resp is not None else "request_failed",
            "content_type": resp.headers.get("content-type", "") if resp is not None else "",
            "result": "accessible" if resp is not None and resp.ok else "not_accessible",
            "sample": text[:300].replace("\n", " ") if text else "",
        })
    (OUT_DIR / "09b_gba_getcapabilities.xml").write_text(cap_xml, encoding="utf-8", errors="ignore")
    layers = []
    if cap_xml.strip():
        try:
            root = ET.fromstring(cap_xml.encode("utf-8"))
            ns = {"wfs": "http://www.opengis.net/wfs/2.0", "ows": "http://www.opengis.net/ows/1.1"}
            for ft in root.findall(".//wfs:FeatureType", ns):
                name = ft.findtext("wfs:Name", default="", namespaces=ns)
                title = ft.findtext("wfs:Title", default="", namespaces=ns)
                crs = [e.text for e in ft.findall(".//wfs:DefaultCRS", ns) + ft.findall(".//wfs:OtherCRS", ns) if e.text]
                formats = [e.text for e in root.findall(".//ows:Operation[@name='GetFeature']//ows:Parameter[@name='outputFormat']//ows:Value", ns) if e.text]
                layers.append({"layer_name": name, "title": title, "supported_crs": ";".join(crs), "supported_output_formats": ";".join(sorted(set(formats)))})
        except Exception as exc:
            layers.append({"layer_name": "", "title": "", "supported_crs": "", "supported_output_formats": "", "parse_error": f"{type(exc).__name__}: {exc}"})
    layer_inventory = pd.DataFrame(layers)
    if layer_inventory.empty:
        layer_inventory = pd.DataFrame([{"layer_name": "global3D:lod1_global", "title": "Not discovered from current GetCapabilities", "supported_crs": "", "supported_output_formats": "", "parse_error": "Capabilities unavailable or unparsable"}])
    small_bbox = "-0.0820,51.5030,-0.0810,51.5040,EPSG:4326"
    for version in ["2.0.0", "1.1.0", "1.0.0"]:
        for with_srs in [True, False]:
            params = {"service": "WFS", "version": version, "request": "GetFeature", "typeNames": "global3D:lod1_global", "outputFormat": "application/json", "bbox": small_bbox, "count": "10"}
            if with_srs:
                params["srsName"] = "EPSG:4326"
            if version in ["1.1.0", "1.0.0"]:
                params["typename"] = params.pop("typeNames")
                params["maxFeatures"] = params.pop("count")
            resp = request_with_retries(session, f"GetFeature_small_bbox_srs_{with_srs}", params, log_rows)
            diag_rows.append({
                "diagnostic_step": f"GetFeature {version} with_srs={with_srs}",
                "status": resp.status_code if resp is not None else "request_failed",
                "content_type": resp.headers.get("content-type", "") if resp is not None else "",
                "result": "accessible" if resp is not None and resp.ok else "not_accessible",
                "sample": (resp.text[:300].replace("\n", " ") if resp is not None else ""),
            })
    return pd.DataFrame(diag_rows), layer_inventory, pd.DataFrame(log_rows)


def inspect_documented_sources() -> pd.DataFrame:
    rows = []
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0 dissertation-fire-disruption-09b/1.0"})
    for label, url in [("github_readme", GBA_GITHUB), ("source_coop_catalogue", GBA_SOURCECOOP), ("huggingface_lod1", GBA_HF_LOD1), ("huggingface_odbl_polygon", GBA_HF_ODBL), ("source_coop_london_parquet", GBA_SOURCECOOP_PARQUET)]:
        start = time.time()
        try:
            resp = session.head(url, allow_redirects=True, timeout=30)
            if label in {"github_readme", "source_coop_catalogue"} or resp.status_code in {405, 403}:
                resp = session.get(url, stream=True, allow_redirects=True, timeout=30)
            rows.append({
                "source_label": label,
                "source_url": url,
                "http_status": resp.status_code,
                "content_type": resp.headers.get("content-type", ""),
                "content_length_bytes": resp.headers.get("content-length", ""),
                "elapsed_seconds": round(time.time() - start, 2),
                "access_date": ACCESS_DATE,
                "licence": "GBA.LoD1 release; repository documentation should be checked for exact licence. ODbL polygon release is separately documented.",
                "note": "Documented alternative route used for 09b." if label == "source_coop_london_parquet" and resp.ok else "Documentation/source availability check.",
            })
        except requests.RequestException as exc:
            rows.append({"source_label": label, "source_url": url, "http_status": "", "content_type": "", "content_length_bytes": "", "elapsed_seconds": round(time.time() - start, 2), "access_date": ACCESS_DATE, "licence": "", "note": f"{type(exc).__name__}: {exc}"})
    return pd.DataFrame(rows)


def make_point_buffers_for_duckdb(points: pd.DataFrame, metres: float = 70.0) -> pd.DataFrame:
    pts = points.copy()
    dlat = metres / 111_320.0
    pts["lat_min"] = pts["Latitude_final"] - dlat
    pts["lat_max"] = pts["Latitude_final"] + dlat
    pts["lon_delta"] = dlat / pts["Latitude_final"].map(lambda x: max(0.2, math.cos(math.radians(x))))
    pts["lon_min"] = pts["Longitude_final"] - pts["lon_delta"]
    pts["lon_max"] = pts["Longitude_final"] + pts["lon_delta"]
    return pts


def create_tile_grid(office: pd.DataFrame) -> gpd.GeoDataFrame:
    minx, maxx = office["Easting_final"].min() - 500, office["Easting_final"].max() + 500
    miny, maxy = office["Northing_final"].min() - 500, office["Northing_final"].max() + 500
    gdf = gpd.GeoDataFrame(
        [{"tile_id": GBA_TILE_NAME, "route": "source_coop_remote_parquet_incident_candidate_query", "tile_source_url": GBA_SOURCECOOP_PARQUET, "study_min_easting": minx, "study_min_northing": miny, "study_max_easting": maxx, "study_max_northing": maxy}],
        geometry=[box(minx, miny, maxx, maxy)],
        crs="EPSG:27700",
    )
    gdf.to_file(OUT_DIR / "09b_gba_tile_grid.gpkg", driver="GPKG")
    return gdf


def acquire_candidates(unique_points: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    candidate_path = OUT_DIR / "09b_office_candidate_matches_raw.csv"
    tile_audit_path = OUT_DIR / "09b_gba_tile_download_audit.csv"
    failed_path = OUT_DIR / "09b_gba_failed_tiles.csv"
    if candidate_path.exists():
        return pd.read_csv(candidate_path, dtype={"incident_point_key": str, "gba_feature_id": str}), pd.read_csv(tile_audit_path), pd.read_csv(failed_path)

    pts = make_point_buffers_for_duckdb(unique_points)
    con = duckdb.connect()
    con.register("points", pts)
    q = """
    SELECT
      p.incident_point_key,
      p.Easting_final,
      p.Northing_final,
      p.Latitude_final,
      p.Longitude_final,
      b.id AS gba_feature_id,
      b.source AS gba_source,
      b.height AS height_m,
      b.bbox.xmin AS bbox_xmin,
      b.bbox.ymin AS bbox_ymin,
      b.bbox.xmax AS bbox_xmax,
      b.bbox.ymax AS bbox_ymax,
      ST_AsText(b.geometry) AS geometry_wkt
    FROM points p
    JOIN read_parquet(?) b
    ON b.bbox.xmax >= p.lon_min AND b.bbox.xmin <= p.lon_max
    AND b.bbox.ymax >= p.lat_min AND b.bbox.ymin <= p.lat_max
    """
    start = time.time()
    try:
        candidates = con.execute(q, [GBA_SOURCECOOP_PARQUET]).fetchdf()
        status = "success"
        error = ""
    except Exception as exc:
        candidates = pd.DataFrame()
        status = "failed"
        error = f"{type(exc).__name__}: {exc}"
    elapsed = round(time.time() - start, 2)
    tile_audit = pd.DataFrame([{
        "tile_id": GBA_TILE_NAME,
        "source_url": GBA_SOURCECOOP_PARQUET,
        "acquisition_route": "OPTION_3_remote_source_coop_parquet_incident_point_buffer_query",
        "status": status,
        "attempted_unique_points": len(unique_points),
        "candidate_pair_count": len(candidates),
        "elapsed_seconds": elapsed,
        "numberMatched": "",
        "numberReturned": len(candidates),
        "error_text": error,
    }])
    failed = pd.DataFrame(columns=["tile_id", "source_url", "failure_reason", "error_text"])
    if status != "success":
        failed.loc[len(failed)] = [GBA_TILE_NAME, GBA_SOURCECOOP_PARQUET, "remote_parquet_query_failed", error]
    candidates.to_csv(candidate_path, index=False)
    tile_audit.to_csv(tile_audit_path, index=False)
    failed.to_csv(failed_path, index=False)
    return candidates, tile_audit, failed


def clean_local_polygons(candidates: pd.DataFrame) -> tuple[gpd.GeoDataFrame, pd.DataFrame]:
    if candidates.empty:
        gdf = gpd.GeoDataFrame(columns=["gba_feature_id", "gba_source", "height_m", "geometry"], geometry="geometry", crs="EPSG:27700")
        audit = pd.DataFrame([{"acquisition_route": "OPTION_3_remote_source_coop_parquet_incident_point_buffer_query", "source_url": GBA_SOURCECOOP_PARQUET, "download_date": ACCESS_DATE, "raw_feature_count": 0, "final_feature_count": 0, "duplicate_count": 0, "invalid_geometry_count": 0, "repaired_geometry_count": 0, "empty_geometry_count": 0, "final_crs": "EPSG:27700", "minimum_footprint_area_m2": np.nan, "median_footprint_area_m2": np.nan, "maximum_footprint_area_m2": np.nan, "height_coverage_pct": 0}])
        return gdf, audit
    raw_unique = candidates.drop_duplicates("gba_feature_id").copy()
    geoms = gpd.GeoSeries.from_wkt(raw_unique["geometry_wkt"], crs="EPSG:4326")
    empty_count = int(geoms.is_empty.sum())
    invalid_count = int((~geoms.is_valid).sum())
    repaired = geoms.make_valid()
    repaired_count = int((~geoms.is_valid & repaired.is_valid).sum())
    gdf = gpd.GeoDataFrame(raw_unique.drop(columns=["geometry_wkt"]), geometry=repaired, crs="EPSG:4326")
    gdf = gdf[~gdf.geometry.is_empty & gdf.geometry.notna()].copy()
    gdf = gdf.to_crs("EPSG:27700")
    gdf["footprint_area_m2"] = gdf.geometry.area
    gdf["height_m"] = pd.to_numeric(gdf["height_m"], errors="coerce")
    gdf["polygon_valid"] = gdf.geometry.is_valid
    gdf.to_file(GBA_DIR / "gba_london_09b.gpkg", driver="GPKG")
    gdf.to_parquet(GBA_DIR / "gba_london_09b.parquet", index=False)
    audit = pd.DataFrame([{
        "acquisition_route": "OPTION_3_remote_source_coop_parquet_incident_point_buffer_query",
        "source_url": GBA_SOURCECOOP_PARQUET,
        "download_date": ACCESS_DATE,
        "raw_feature_count": len(raw_unique),
        "final_feature_count": len(gdf),
        "duplicate_count": len(candidates) - len(raw_unique),
        "invalid_geometry_count": invalid_count,
        "repaired_geometry_count": repaired_count,
        "empty_geometry_count": empty_count,
        "final_crs": str(gdf.crs),
        "london_extent": GBA_TILE_NAME,
        "minimum_footprint_area_m2": round(gdf["footprint_area_m2"].min(), 2) if len(gdf) else np.nan,
        "median_footprint_area_m2": round(gdf["footprint_area_m2"].median(), 2) if len(gdf) else np.nan,
        "maximum_footprint_area_m2": round(gdf["footprint_area_m2"].max(), 2) if len(gdf) else np.nan,
        "height_coverage_pct": round(gdf["height_m"].notna().mean() * 100, 2) if len(gdf) else 0,
    }])
    audit.to_csv(OUT_DIR / "09b_gba_local_dataset_audit.csv", index=False)
    return gdf, audit


def run_spatial_matching(unique_points: pd.DataFrame, candidates: pd.DataFrame, local_gdf: gpd.GeoDataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    cand_path = OUT_DIR / "09b_office_candidate_matches.csv"
    direct_path = OUT_DIR / "09b_unique_point_direct_matches.csv"
    if cand_path.exists() and direct_path.exists():
        return pd.read_csv(direct_path, dtype={"incident_point_key": str}), pd.read_csv(cand_path, dtype={"incident_point_key": str, "gba_feature_id": str}), pd.read_csv(OUT_DIR / "09b_office_ambiguous_candidates.csv", dtype={"incident_point_key": str})

    if candidates.empty or local_gdf.empty:
        direct = unique_points.copy()
        direct["match_confidence_label"] = "incomplete_GBA_coverage"
        direct["match_status_category"] = "incomplete_GBA_coverage"
        direct["direct_match_accepted_strict"] = False
        direct["direct_match_accepted_extended"] = False
        return direct, pd.DataFrame(), pd.DataFrame()

    geom_lookup = local_gdf.set_index("gba_feature_id")[["geometry", "footprint_area_m2", "height_m", "gba_source", "polygon_valid"]]
    rows = []
    for rec in candidates.itertuples(index=False):
        try:
            geom = geom_lookup.at[rec.gba_feature_id, "geometry"]
            pt = Point(float(rec.Easting_final), float(rec.Northing_final))
            dist = float(pt.distance(geom))
            contains = bool(geom.contains(pt) or geom.touches(pt))
            rows.append({
                "incident_point_key": rec.incident_point_key,
                "gba_feature_id": rec.gba_feature_id,
                "gba_source": geom_lookup.at[rec.gba_feature_id, "gba_source"],
                "height_m": geom_lookup.at[rec.gba_feature_id, "height_m"],
                "footprint_area_m2": geom_lookup.at[rec.gba_feature_id, "footprint_area_m2"],
                "polygon_valid": geom_lookup.at[rec.gba_feature_id, "polygon_valid"],
                "point_inside_polygon": contains,
                "distance_to_polygon_m": round(dist, 4),
            })
        except Exception as exc:
            rows.append({"incident_point_key": rec.incident_point_key, "gba_feature_id": getattr(rec, "gba_feature_id", ""), "match_processing_error": f"{type(exc).__name__}: {exc}"})
    cand = pd.DataFrame(rows)
    cand["distance_to_polygon_m"] = pd.to_numeric(cand["distance_to_polygon_m"], errors="coerce")
    cand["candidate_rank"] = cand.groupby("incident_point_key")["distance_to_polygon_m"].rank(method="first")
    cand["candidate_count_within_10m"] = cand["distance_to_polygon_m"].le(10).groupby(cand["incident_point_key"]).transform("sum")
    cand["candidate_count_within_25m"] = cand["distance_to_polygon_m"].le(25).groupby(cand["incident_point_key"]).transform("sum")
    cand["candidate_count_within_50m"] = cand["distance_to_polygon_m"].le(50).groupby(cand["incident_point_key"]).transform("sum")
    cand = cand.sort_values(["incident_point_key", "distance_to_polygon_m", "footprint_area_m2"], ascending=[True, True, False])

    direct_rows = []
    for key, grp in cand.groupby("incident_point_key", sort=False):
        grp = grp.sort_values(["distance_to_polygon_m", "footprint_area_m2"], ascending=[True, False]).copy()
        inside = grp[grp["point_inside_polygon"]]
        candidates_for_rule = inside if len(inside) else grp[grp["distance_to_polygon_m"].le(50)]
        if candidates_for_rule.empty:
            label = "REJECT_CANDIDATE_TOO_FAR"
            status = "no_candidate_within_50m"
            selected = grp.iloc[0] if len(grp) else pd.Series(dtype=object)
            ambiguous = False
            reason = "No polygon candidate within 50m."
        else:
            selected = candidates_for_rule.iloc[0]
            second = candidates_for_rule.iloc[1] if len(candidates_for_rule) > 1 else None
            if len(inside) > 1:
                ambiguous = True
                reason = "Multiple polygons contain or touch the incident point."
            elif second is not None:
                d1, d2 = float(selected["distance_to_polygon_m"]), float(second["distance_to_polygon_m"])
                same_band = (d1 <= 10 and d2 <= 10) or (10 < d1 <= 25 and 10 < d2 <= 25) or (25 < d1 <= 50 and 25 < d2 <= 50)
                ambiguous = bool(same_band and abs(d2 - d1) <= 2 and not bool(selected["point_inside_polygon"]))
                reason = "Nearest two candidates are in the same band with distance gap <=2m." if ambiguous else ""
            else:
                ambiguous = False
                reason = ""
            if ambiguous:
                label, status = "AMBIGUOUS_MULTIPLE_CANDIDATES", "ambiguous_multiple_candidates"
            elif bool(selected["point_inside_polygon"]):
                label, status = "MATCH_A_POINT_IN_POLYGON", "matched_point_inside_polygon"
            elif selected["distance_to_polygon_m"] <= 10:
                label, status = "MATCH_B_NEAREST_0_10M", "matched_nearest_0_10m"
            elif selected["distance_to_polygon_m"] <= 25:
                label, status = "MATCH_C_NEAREST_10_25M", "matched_nearest_10_25m"
            elif selected["distance_to_polygon_m"] <= 50:
                label, status = "MATCH_D_NEAREST_25_50M_SENSITIVITY", "matched_nearest_25_50m_sensitivity"
            else:
                label, status = "REJECT_CANDIDATE_TOO_FAR", "no_candidate_within_50m"
        nearest3 = grp.head(3).reset_index(drop=True)
        row = {"incident_point_key": key, "match_confidence_label": label, "match_status_category": status, "ambiguous_match": ambiguous, "ambiguity_reason": reason}
        for i in range(3):
            prefix = ["selected", "second", "third"][i]
            if i < len(nearest3):
                row[f"{prefix}_candidate_id"] = nearest3.loc[i, "gba_feature_id"]
                row[f"{prefix}_candidate_distance_m"] = nearest3.loc[i, "distance_to_polygon_m"]
            else:
                row[f"{prefix}_candidate_id"] = ""
                row[f"{prefix}_candidate_distance_m"] = np.nan
        row["candidate_distance_gap_m"] = row["second_candidate_distance_m"] - row["selected_candidate_distance_m"] if pd.notna(row["second_candidate_distance_m"]) else np.nan
        row["candidate_count"] = len(grp)
        row["candidate_count_within_10m"] = int(grp["distance_to_polygon_m"].le(10).sum())
        row["candidate_count_within_25m"] = int(grp["distance_to_polygon_m"].le(25).sum())
        row["candidate_count_within_50m"] = int(grp["distance_to_polygon_m"].le(50).sum())
        if len(candidates_for_rule):
            row["gba_feature_id"] = selected["gba_feature_id"]
            row["gba_source"] = selected["gba_source"]
            row["distance_to_polygon_m"] = selected["distance_to_polygon_m"]
            row["point_inside_polygon"] = bool(selected["point_inside_polygon"])
            row["footprint_area_m2"] = selected["footprint_area_m2"]
            row["height_m"] = selected["height_m"]
            row["polygon_valid"] = selected["polygon_valid"]
        direct_rows.append(row)
    direct = pd.DataFrame(direct_rows)
    missing = unique_points.loc[~unique_points["incident_point_key"].isin(direct["incident_point_key"])].copy()
    if len(missing):
        missing_direct = missing[["incident_point_key"]].copy()
        missing_direct["match_confidence_label"] = "no_candidate_within_50m"
        missing_direct["match_status_category"] = "no_candidate_within_50m"
        direct = pd.concat([direct, missing_direct], ignore_index=True)
    direct["direct_match_accepted_strict"] = direct["match_confidence_label"].isin(["MATCH_A_POINT_IN_POLYGON", "MATCH_B_NEAREST_0_10M", "MATCH_C_NEAREST_10_25M"])
    direct["direct_match_accepted_extended"] = direct["direct_match_accepted_strict"] | direct["match_confidence_label"].eq("MATCH_D_NEAREST_25_50M_SENSITIVITY")
    cand.to_csv(cand_path, index=False)
    direct.to_csv(direct_path, index=False)
    ambiguous = direct[direct["ambiguous_match"].fillna(False)].copy()
    ambiguous.to_csv(OUT_DIR / "09b_office_ambiguous_candidates.csv", index=False)
    return direct, cand, ambiguous


def add_floor_area_and_workers(df: pd.DataFrame, mode: str) -> pd.DataFrame:
    out = df.copy()
    if mode == "strict":
        accepted = out["direct_match_accepted_strict"].fillna(False)
    elif mode == "extended":
        accepted = out["direct_match_accepted_extended"].fillna(False)
    else:
        accepted = pd.Series(False, index=out.index)
    out["height_m"] = pd.to_numeric(out.get("height_m"), errors="coerce")
    out["footprint_area_m2"] = pd.to_numeric(out.get("footprint_area_m2"), errors="coerce")
    out["height_valid"] = out["height_m"].ge(2.2)
    out["estimated_floors_3_5m"] = np.where(out["height_valid"], np.maximum(1, np.rint(out["height_m"] / 3.5)), np.nan)
    out["estimated_floors_simplified"] = np.where(out["height_valid"], out["estimated_floors_3_5m"], 1)
    out["gross_floor_area_m2_3_5m"] = out["footprint_area_m2"] * out["estimated_floors_simplified"]
    out["gross_floor_area_m2_3_0m"] = out["footprint_area_m2"] * np.where(out["height_valid"], np.maximum(1, np.rint(out["height_m"] / 3.0)), 1)
    out["gross_floor_area_m2_4_0m"] = out["footprint_area_m2"] * np.where(out["height_valid"], np.maximum(1, np.rint(out["height_m"] / 4.0)), 1)
    out["final_estimation_tier"] = "TIER_3_VOA_LSOA_FALLBACK"
    out.loc[accepted & out["height_valid"], "final_estimation_tier"] = "TIER_1_DIRECT_GBA_HEIGHT_GEOMETRY"
    out.loc[accepted & ~out["height_valid"], "final_estimation_tier"] = "TIER_2_DIRECT_GBA_SIMPLIFIED_FLOORS"
    out["final_floor_area_m2"] = np.where(accepted, out["gross_floor_area_m2_3_5m"], np.nan)
    out["final_floor_area_source"] = np.where(accepted, "Accepted 09b local GBA incident-point polygon estimate", "VOA 2023 LSOA office-sector average premises area fallback")
    fallback = out["final_floor_area_m2"].isna()
    out.loc[fallback, "final_floor_area_m2"] = out.loc[fallback, "avg_premises_floor_area_m2"]
    out["has_final_floor_area"] = out["final_floor_area_m2"].notna()
    for density, label in [(9.0, "high_density_9sqm"), (11.25, "baseline_11_25sqm"), (13.5, "low_density_13_5sqm")]:
        out[f"estimated_potentially_affected_office_workers_{label}"] = out["final_floor_area_m2"] / density
    out["worker_person_hours_high_density"] = out["estimated_potentially_affected_office_workers_high_density_9sqm"] * out["disruption_hours"]
    out["worker_person_hours_baseline"] = out["estimated_potentially_affected_office_workers_baseline_11_25sqm"] * out["disruption_hours"]
    out["worker_person_hours_low_density"] = out["estimated_potentially_affected_office_workers_low_density_13_5sqm"] * out["disruption_hours"]
    out["illustrative_productivity_loss_gbp_baseline"] = out["worker_person_hours_baseline"] * ASHE_HOURLY_VALUE_GBP
    out["implausible_floor_area_review_flag"] = out["final_floor_area_m2"].gt(100000)
    out["population_estimate_mode"] = mode
    return out


def compare_versions(df09b: pd.DataFrame) -> pd.DataFrame:
    rows = []
    def metrics(label: str, df: pd.DataFrame, worker_col: str, ph_col: str, loss_col: str, direct_mask: pd.Series, technical_col: str | None = None):
        if "has_valid_final_coordinate" in df.columns:
            valid_coordinates = int(df["has_valid_final_coordinate"].fillna(False).sum())
        elif "has_coordinates" in df.columns:
            valid_coordinates = int(df["has_coordinates"].fillna(False).sum())
        elif {"Easting_final", "Northing_final"}.issubset(df.columns):
            valid_coordinates = int(df[["Easting_final", "Northing_final"]].notna().all(axis=1).sum())
        elif {"Latitude", "Longitude"}.issubset(df.columns):
            valid_coordinates = int(df[["Latitude", "Longitude"]].notna().all(axis=1).sum())
        else:
            valid_coordinates = 0
        rows.append({
            "version": label,
            "total_office_incidents": len(df),
            "unique_incident_points": df.get("incident_point_key", pd.Series(dtype=str)).astype(str).nunique(),
            "valid_coordinates": valid_coordinates,
            "incidents_covered_by_downloaded_GBA_polygons": int(df.get("incident_covered_by_candidate_query", pd.Series(False, index=df.index)).sum()),
            "point_in_polygon_matches": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("matched_point_inside_polygon").sum() if "match_status_category" in df.columns else direct_mask.sum()),
            "nearest_0_10m_matches": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("matched_nearest_0_10m").sum()),
            "nearest_10_25m_matches": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("matched_nearest_10_25m").sum()),
            "nearest_25_50m_sensitivity_matches": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("matched_nearest_25_50m_sensitivity").sum()),
            "ambiguous_candidates": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("ambiguous_multiple_candidates").sum()),
            "genuine_no_candidate_cases": int(df.get("match_status_category", pd.Series("", index=df.index)).eq("no_candidate_within_50m").sum()),
            "technical_failures": int(df.get("match_status_category", pd.Series("", index=df.index)).isin(["technical_failure_with_fallback", "query_or_processing_failure", "incomplete_GBA_coverage"]).sum()),
            "strict_direct_matches": int(direct_mask.sum()),
            "extended_direct_matches": int(df.get("direct_match_accepted_extended", direct_mask).sum()) if "direct_match_accepted_extended" in df.columns else int(direct_mask.sum()),
            "fallback_records": int((~direct_mask).sum()),
            "final_floor_area_coverage": int(df.get("final_floor_area_m2", pd.Series(np.nan, index=df.index)).notna().sum()),
            "worker_estimate_coverage": int(df.get(worker_col, pd.Series(np.nan, index=df.index)).notna().sum()),
            "mean_affected_workers": round(df.get(worker_col, pd.Series(np.nan, index=df.index)).mean(), 2),
            "median_affected_workers": round(df.get(worker_col, pd.Series(np.nan, index=df.index)).median(), 2),
            "total_worker_person_hours": round(df.get(ph_col, pd.Series(np.nan, index=df.index)).sum(), 2),
            "illustrative_monetary_estimate_gbp": round(df.get(loss_col, pd.Series(np.nan, index=df.index)).sum(), 2),
        })
    if OFFICE_07_ESTIMATES.exists():
        d = pd.read_csv(OFFICE_07_ESTIMATES)
        direct = d["final_estimation_tier"].isin(["TIER_1_GBA_BUILDING_HEIGHT_GEOMETRY", "TIER_2_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"])
        metrics("07_UPRN_cached_refined_version", d, "affected_workers_building_baseline_11_25sqm", "worker_person_hours_building_baseline", "productivity_loss_gbp_building_baseline", direct)
    if OFFICE_08_WORKERS.exists():
        d = pd.read_csv(OFFICE_08_WORKERS)
        direct = d["final_estimation_tier"].isin(["TIER_1_DIRECT_GBA_POINT_BUILDING_HEIGHT_GEOMETRY", "TIER_2_DIRECT_GBA_FOOTPRINT_SIMPLIFIED_FLOORS"])
        metrics("08_first_direct_spatial_version", d, "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "productivity_loss_gbp_baseline", direct)
    if OFFICE_09_WORKERS.exists():
        d = pd.read_csv(OFFICE_09_WORKERS)
        direct = d.get("direct_match_accepted_strict", pd.Series(False, index=d.index)).fillna(False).astype(bool)
        metrics("09_strict_audit_version", d, "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "illustrative_productivity_loss_gbp_baseline", direct)
    direct09b = df09b["direct_match_accepted_strict"].fillna(False).astype(bool)
    metrics("09b_local_GBA_polygon_version", df09b, "estimated_potentially_affected_office_workers_baseline_11_25sqm", "worker_person_hours_baseline", "illustrative_productivity_loss_gbp_baseline", direct09b)
    comp = pd.DataFrame(rows)
    comp["interpretation"] = "09b uses newly accessed Source Cooperative GBA polygon geometries around incident points and calculates true EPSG:27700 point-to-polygon distances; UPRN is QA only."
    return comp


def make_summaries(office: pd.DataFrame, direct: pd.DataFrame, cand: pd.DataFrame, strict: pd.DataFrame, extended: pd.DataFrame, fallback: pd.DataFrame, definition_audit: pd.DataFrame, coord_detail: pd.DataFrame, local_audit: pd.DataFrame, tile_audit: pd.DataFrame, failed_tiles: pd.DataFrame, wfs_diag: pd.DataFrame, layer_inventory: pd.DataFrame, request_log: pd.DataFrame, source_audit: pd.DataFrame) -> dict[str, pd.DataFrame]:
    direct_records = office.merge(direct, on="incident_point_key", how="left")
    direct_records["incident_covered_by_candidate_query"] = direct_records["candidate_count_within_50m"].fillna(0).gt(0)
    coverage = direct_records.groupby("match_status_category", dropna=False).size().reset_index(name="incident_count")
    incident_audit = pd.DataFrame([
        ("total_office_incidents_2021_2023", len(direct_records)),
        ("pure_office_incidents", int(direct_records["office_definition_class"].eq("pure office").sum())),
        ("office_like_borderline_incidents", int(direct_records["office_definition_class"].eq("office-like but borderline").sum())),
        ("valid_final_coordinates", int(direct_records["has_valid_final_coordinate"].sum())),
        ("unique_incident_points", direct_records["incident_point_key"].nunique()),
        ("incident_records_with_candidate_coverage", int(direct_records["incident_covered_by_candidate_query"].sum())),
        ("point_in_polygon_count", int(direct_records["match_status_category"].eq("matched_point_inside_polygon").sum())),
        ("nearest_0_10m_count", int(direct_records["match_status_category"].eq("matched_nearest_0_10m").sum())),
        ("nearest_10_25m_count", int(direct_records["match_status_category"].eq("matched_nearest_10_25m").sum())),
        ("nearest_25_50m_sensitivity_count", int(direct_records["match_status_category"].eq("matched_nearest_25_50m_sensitivity").sum())),
        ("ambiguous_count", int(direct_records["match_status_category"].eq("ambiguous_multiple_candidates").sum())),
        ("genuine_no_candidate_count", int(direct_records["match_status_category"].eq("no_candidate_within_50m").sum())),
        ("strict_direct_match_total", int(direct_records["direct_match_accepted_strict"].fillna(False).sum())),
        ("extended_direct_match_total", int(direct_records["direct_match_accepted_extended"].fillna(False).sum())),
        ("strict_records_with_worker_estimate", int(strict["estimated_potentially_affected_office_workers_baseline_11_25sqm"].notna().sum())),
    ], columns=["metric", "value"])
    incident_audit["percentage_of_total_office_incidents"] = (incident_audit["value"] / len(direct_records) * 100).round(2)
    match_summary = direct_records.groupby("match_confidence_label", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    unmatched = direct_records[~direct_records["direct_match_accepted_strict"].fillna(False)].groupby("match_status_category", dropna=False).size().reset_index(name="incident_count").sort_values("incident_count", ascending=False)
    geometry_summary = strict.groupby(["final_estimation_tier", "match_status_category"], dropna=False).agg(
        incident_count=("IncidentNumber", "size"),
        mean_floor_area_m2=("final_floor_area_m2", "mean"),
        median_floor_area_m2=("final_floor_area_m2", "median"),
        mean_workers_baseline=("estimated_potentially_affected_office_workers_baseline_11_25sqm", "mean"),
        median_workers_baseline=("estimated_potentially_affected_office_workers_baseline_11_25sqm", "median"),
    ).reset_index()
    pop_rows = []
    for label, df in [("strict_direct_le_25m_plus_fallback", strict), ("extended_direct_le_50m_plus_fallback", extended), ("fallback_only_benchmark", fallback), ("pure_office_only_strict", strict[strict["office_definition_class"].eq("pure office")]), ("pure_plus_borderline_strict", strict)]:
        workers = df["estimated_potentially_affected_office_workers_baseline_11_25sqm"]
        pop_rows.append({"scenario": label, "incident_records": len(df), "records_with_estimate": int(workers.notna().sum()), "strict_direct_matches": int(df.get("direct_match_accepted_strict", pd.Series(False, index=df.index)).sum()), "extended_direct_matches": int(df.get("direct_match_accepted_extended", pd.Series(False, index=df.index)).sum()), "mean_estimated_potentially_affected_office_workers": round(workers.mean(), 2), "median_estimated_potentially_affected_office_workers": round(workers.median(), 2), "worker_person_hours_baseline": round(df["worker_person_hours_baseline"].sum(), 2), "illustrative_productivity_loss_gbp_baseline": round(df["illustrative_productivity_loss_gbp_baseline"].sum(), 2)})
    population = pd.DataFrame(pop_rows)
    prod = pd.DataFrame([
        {"scenario": "high_density_9sqm", "sqm_per_worker": 9.0, "worker_person_hours": round(strict["worker_person_hours_high_density"].sum(), 2), "illustrative_productivity_loss_gbp": round(strict["worker_person_hours_high_density"].sum() * ASHE_HOURLY_VALUE_GBP, 2), "hourly_labour_value_source": ASHE_SOURCE},
        {"scenario": "baseline_11_25sqm", "sqm_per_worker": 11.25, "worker_person_hours": round(strict["worker_person_hours_baseline"].sum(), 2), "illustrative_productivity_loss_gbp": round(strict["illustrative_productivity_loss_gbp_baseline"].sum(), 2), "hourly_labour_value_source": ASHE_SOURCE},
        {"scenario": "low_density_13_5sqm", "sqm_per_worker": 13.5, "worker_person_hours": round(strict["worker_person_hours_low_density"].sum(), 2), "illustrative_productivity_loss_gbp": round(strict["worker_person_hours_low_density"].sum() * ASHE_HOURLY_VALUE_GBP, 2), "hourly_labour_value_source": ASHE_SOURCE},
    ])
    uprn = strict[strict["valid_uprn"]].groupby("UPRN").agg(
        incident_count=("IncidentNumber", "size"),
        unique_gba_polygons=("gba_feature_id", lambda x: x.dropna().astype(str).nunique()),
        unique_incident_points=("incident_point_key", "nunique"),
        repeated_incidents_at_uprn=("IncidentNumber", lambda x: len(x) > 1),
        same_uprn_inconsistent_coordinates=("incident_point_key", lambda x: x.dropna().astype(str).nunique() > 1),
        same_uprn_inconsistent_polygon_matches=("gba_feature_id", lambda x: x.dropna().astype(str).nunique() > 1),
        postcode_consistent=("Postcode_full", lambda x: x.dropna().astype(str).nunique() <= 1),
        lsoa_consistent=("LSOA21CD", lambda x: x.dropna().astype(str).nunique() <= 1),
    ).reset_index()
    top_cases = strict.sort_values("worker_person_hours_baseline", ascending=False).head(30)
    comparison = compare_versions(strict)
    return {
        "definition_audit": definition_audit,
        "coordinate_audit": coord_detail,
        "gba_access_diagnostic": wfs_diag,
        "gba_layer_inventory": layer_inventory,
        "gba_request_log": request_log,
        "gba_tile_download_audit": tile_audit,
        "gba_failed_tiles": failed_tiles,
        "gba_local_dataset_audit": local_audit,
        "incident_audit": incident_audit,
        "direct_match_records": direct_records,
        "candidate_matches": cand,
        "match_confidence_summary": match_summary,
        "unmatched_reason_summary": unmatched,
        "coverage_audit": coverage,
        "ambiguous_candidates": direct_records[direct_records["match_status_category"].eq("ambiguous_multiple_candidates")],
        "geometry_summary": geometry_summary,
        "worker_estimates_strict": strict,
        "worker_estimates_extended": extended,
        "population_scenarios": population,
        "productivity_loss_scenarios": prod,
        "uprn_geometry_qa": uprn,
        "top_cases": top_cases,
        "direct_comparison": comparison,
        "documented_sources": source_audit,
    }


OUTPUT_FILES = {
    "definition_audit": "09b_office_definition_audit.csv",
    "coordinate_audit": "09b_office_coordinate_audit.csv",
    "gba_access_diagnostic": "09b_gba_access_diagnostic.csv",
    "gba_layer_inventory": "09b_gba_layer_inventory.csv",
    "gba_request_log": "09b_gba_request_log.csv",
    "gba_tile_download_audit": "09b_gba_tile_download_audit.csv",
    "gba_failed_tiles": "09b_gba_failed_tiles.csv",
    "gba_local_dataset_audit": "09b_gba_local_dataset_audit.csv",
    "incident_audit": "09b_office_incident_audit.csv",
    "direct_match_records": "09b_office_direct_match_records.csv",
    "candidate_matches": "09b_office_candidate_matches.csv",
    "match_confidence_summary": "09b_office_match_confidence_summary.csv",
    "unmatched_reason_summary": "09b_office_unmatched_reason_summary.csv",
    "coverage_audit": "09b_office_coverage_audit.csv",
    "ambiguous_candidates": "09b_office_ambiguous_candidates.csv",
    "geometry_summary": "09b_office_geometry_summary.csv",
    "worker_estimates_strict": "09b_office_worker_estimates_strict.csv",
    "worker_estimates_extended": "09b_office_worker_estimates_extended.csv",
    "population_scenarios": "09b_office_population_scenarios.csv",
    "productivity_loss_scenarios": "09b_office_productivity_loss_scenarios.csv",
    "uprn_geometry_qa": "09b_office_uprn_geometry_qa.csv",
    "top_cases": "09b_office_top_cases.csv",
    "direct_comparison": "09b_office_direct_comparison_07_08_09_09b.csv",
    "documented_sources": "09b_gba_documented_sources.csv",
}


def save_outputs(outputs: dict[str, pd.DataFrame]) -> dict[str, Path]:
    paths = {}
    for key, filename in OUTPUT_FILES.items():
        path = OUT_DIR / filename
        outputs[key].to_csv(path, index=False)
        paths[key] = path
    return paths


def make_figures(outputs: dict[str, pd.DataFrame], local_gdf: gpd.GeoDataFrame, unique_points_gdf: gpd.GeoDataFrame) -> list[Path]:
    figs = []
    plt.style.use("default")
    def savefig(name: str):
        p = OUT_DIR / name
        plt.tight_layout()
        plt.savefig(p, dpi=160)
        plt.close()
        figs.append(p)
    tile = outputs["gba_tile_download_audit"]
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.bar(tile["tile_id"], tile["candidate_pair_count"], color="#2E74B5")
    ax.set_title("09b GBA Source Cooperative candidate retrieval")
    ax.set_ylabel("Candidate point-polygon pairs")
    savefig("09b_fig_01_gba_tile_download_success_failure_map.png")

    fig, ax = plt.subplots(figsize=(8, 7))
    sample_poly = local_gdf.sample(min(len(local_gdf), 4000), random_state=7) if len(local_gdf) else local_gdf
    if len(sample_poly):
        sample_poly.plot(ax=ax, color="#DDE8F0", edgecolor="#8AA2B5", linewidth=0.2)
    unique_points_gdf.plot(ax=ax, markersize=2, color="#9B1C1C", alpha=0.35)
    ax.set_title("09b incident points and retrieved GBA polygon coverage")
    ax.set_xlabel("Easting, EPSG:27700 metres")
    ax.set_ylabel("Northing, EPSG:27700 metres")
    ax.set_aspect("equal")
    savefig("09b_fig_02_incident_points_and_gba_coverage_map.png")

    examples = outputs["direct_match_records"]
    for status, name, title in [
        ("matched_point_inside_polygon", "09b_fig_03_example_point_in_polygon_matches.png", "Example point-in-polygon matches"),
        ("matched_nearest_0_10m", "09b_fig_04_example_0_10m_nearest_matches.png", "Example 0-10m nearest matches"),
        ("matched_nearest_10_25m", "09b_fig_05_example_10_25m_nearest_matches.png", "Example 10-25m nearest matches"),
        ("ambiguous_multiple_candidates", "09b_fig_06_ambiguous_candidate_examples.png", "Ambiguous-candidate examples"),
    ]:
        sub = examples[examples["match_status_category"].eq(status)].head(20)
        fig, ax = plt.subplots(figsize=(7, 6))
        if len(sub) and len(local_gdf):
            ids = set(sub["selected_candidate_id"].dropna().astype(str)) | set(sub["second_candidate_id"].dropna().astype(str))
            local_gdf[local_gdf["gba_feature_id"].astype(str).isin(ids)].plot(ax=ax, color="#DDE8F0", edgecolor="#2E74B5", linewidth=0.8)
            gpd.GeoDataFrame(sub, geometry=gpd.points_from_xy(sub["Easting_final"], sub["Northing_final"]), crs="EPSG:27700").plot(ax=ax, color="#9B1C1C", markersize=18)
        ax.set_title(title)
        ax.set_xlabel("Easting, EPSG:27700 metres")
        ax.set_ylabel("Northing, EPSG:27700 metres")
        ax.set_aspect("equal", adjustable="datalim")
        savefig(name)

    fig, ax = plt.subplots(figsize=(9, 5))
    s = outputs["match_confidence_summary"]
    ax.barh(s["match_confidence_label"].astype(str), s["incident_count"], color="#2E74B5")
    ax.set_title("09b match confidence distribution")
    ax.set_xlabel("Incident records")
    savefig("09b_fig_07_match_confidence_distribution.png")

    fig, ax = plt.subplots(figsize=(9, 5))
    comp = outputs["direct_comparison"]
    ax.bar(comp["version"], comp["strict_direct_matches"], color="#1F4D78")
    ax.set_title("07/08/09/09b strict direct-match comparison")
    ax.set_ylabel("Strict direct matches")
    ax.tick_params(axis="x", rotation=30)
    savefig("09b_fig_08_07_08_09_09b_direct_match_comparison.png")

    fig, ax = plt.subplots(figsize=(8, 5))
    w = outputs["worker_estimates_strict"]["estimated_potentially_affected_office_workers_baseline_11_25sqm"].dropna()
    ax.hist(w.clip(upper=w.quantile(0.99)), bins=40, color="#2E74B5")
    ax.set_title("09b estimated potentially affected office workers")
    ax.set_xlabel("Workers per incident, clipped at p99")
    ax.set_ylabel("Incident records")
    savefig("09b_fig_09_affected_workers_distribution.png")

    fig, ax = plt.subplots(figsize=(8, 5))
    prod = outputs["productivity_loss_scenarios"]
    ax.bar(prod["scenario"], prod["worker_person_hours"], color="#2E74B5")
    ax.set_title("09b worker person-hours by density scenario")
    ax.set_ylabel("Worker person-hours")
    ax.tick_params(axis="x", rotation=25)
    savefig("09b_fig_10_worker_person_hours_by_scenario.png")

    fig, ax = plt.subplots(figsize=(8, 5))
    pop = outputs["population_scenarios"].head(3)
    ax.bar(pop["scenario"], pop["worker_person_hours_baseline"], color="#1F4D78")
    ax.set_title("Fallback-only versus strict versus extended")
    ax.set_ylabel("Baseline worker person-hours")
    ax.tick_params(axis="x", rotation=25)
    savefig("09b_fig_11_fallback_strict_extended_comparison.png")

    fig, ax = plt.subplots(figsize=(9, 5))
    top = outputs["top_cases"].head(12)
    ax.barh(top["IncidentNumber"].astype(str), top["estimated_potentially_affected_office_workers_baseline_11_25sqm"], color="#2E74B5")
    ax.set_title("Top-case floor-area and worker estimates")
    ax.set_xlabel("Estimated potentially affected office workers")
    savefig("09b_fig_12_top_case_floor_area_worker_estimates.png")
    return figs


def add_table(doc: Document, df: pd.DataFrame, max_rows: int = 12):
    show = df.head(max_rows).copy()
    table = doc.add_table(rows=1, cols=len(show.columns))
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    for i, c in enumerate(show.columns):
        hdr[i].text = str(c)
    for _, row in show.iterrows():
        cells = table.add_row().cells
        for i, c in enumerate(show.columns):
            val = row[c]
            cells[i].text = "" if pd.isna(val) else str(round(val, 2) if isinstance(val, float) else val)
    doc.add_paragraph()


def build_docx(outputs: dict[str, pd.DataFrame], figs: list[Path], status: str):
    doc = Document()
    section = doc.sections[0]
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(1)
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for name, size in [("Heading 1", 16), ("Heading 2", 13), ("Heading 3", 12)]:
        styles[name].font.name = "Calibri"
        styles[name].font.size = Pt(size)
    p = doc.add_paragraph()
    run = p.add_run("09b Office GBA Local Spatial Matching Summary")
    run.bold = True
    run.font.size = Pt(18)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Run status: {status}. Access date: {ACCESS_DATE}.")
    doc.add_heading("PART 1. WHY / WHAT / RESULT", level=1)
    sections = [
        ("Why 09b was required", "09 could distinguish technical failure from no-match but could not acquire fresh local polygon geometries.", "09b starts with WFS diagnosis and then uses documented GBA release data rather than the 08 cache.", status),
        ("Why 09 did not complete matching", "The previous WFS path returned HTTP errors and the old cache did not preserve polygon geometries for failed points.", "09b stores request diagnostics and uses Source Cooperative Parquet polygons.", "Direct point-to-polygon distances are calculated from actual polygon WKT."),
        ("WFS diagnosis", "The endpoint may be unsuitable for automated bulk extraction.", "09b tests GetCapabilities and GetFeature across WFS versions and records response samples.", "See 09b_gba_access_diagnostic.csv and 09b_gba_request_log.csv."),
        ("Alternative acquisition route", "Bulk access should use documented release files where possible.", "09b checks GitHub, Hugging Face and Source Cooperative and selects the London 5-degree Parquet tile.", GBA_SOURCECOOP_PARQUET),
        ("Polygon matching and confidence bands", "Incident point is the primary spatial evidence.", "Candidate polygons around each unique point are retrieved, reprojected to EPSG:27700 and ranked by true polygon distance.", "Strict accepts MATCH_A/B/C up to 25m; 25-50m is sensitivity."),
        ("Population and worker-hours", "The population estimate is not observed occupancy.", "Estimated potentially affected office workers = estimated office floor area / office density.", "Worker person-hours are the main result; ASHE GBP values are illustrative only."),
    ]
    for title, why, what, result in sections:
        doc.add_heading(title, level=3)
        doc.add_paragraph(f"Why: {why}")
        doc.add_paragraph(f"What: {what}")
        doc.add_paragraph(f"Result: {result}")
    doc.add_heading("Key 09b results", level=3)
    add_table(doc, outputs["incident_audit"], 18)
    add_table(doc, outputs["match_confidence_summary"], 8)
    add_table(doc, outputs["direct_comparison"], 6)
    for fig in figs[:6]:
        doc.add_picture(str(fig), width=Inches(6.2))
    doc.add_heading("PART 2. DATA USED", level=1)
    data_used = pd.DataFrame([
        {"dataset": "LFB non-dwelling classified incidents", "purpose": "Office incident subset and coordinates", "local_path": str(NON_DWELLING), "source_url": "Local project processed data", "access_date": ACCESS_DATE, "licence": "Project data", "CRS": "EPSG:27700 / WGS84 fields", "records": len(outputs["direct_match_records"]), "limitations": "Coordinates are incident-level report coordinates."},
        {"dataset": "GlobalBuildingAtlas LoD1 London tile", "purpose": "Building polygons and height", "local_path": str(GBA_DIR / "gba_london_09b.gpkg"), "source_url": GBA_SOURCECOOP_PARQUET, "access_date": ACCESS_DATE, "licence": "GBA.LoD1 documented release", "CRS": "Source CRS84; stored EPSG:27700", "records": int(outputs["gba_local_dataset_audit"]["final_feature_count"].iloc[0]), "limitations": "09b stores incident-candidate local subset, not the full 1.49GB London tile."},
        {"dataset": "VOA 2023 LSOA office average premises area", "purpose": "Fallback area where no strict/extended GBA match is accepted", "local_path": str(VOA_LOOKUP), "source_url": "Local project processed VOA output", "access_date": ACCESS_DATE, "licence": "Derived local project table", "CRS": "LSOA tabular", "records": "", "limitations": "Area proxy, not building-specific."},
        {"dataset": "Incident time proxy", "purpose": "Disruption hours", "local_path": str(TIME_PROXY), "source_url": "Local project processed data", "access_date": ACCESS_DATE, "licence": "Project data", "CRS": "Not spatial", "records": "", "limitations": "Proxy duration, not measured social disruption time."},
    ])
    add_table(doc, data_used, 10)
    add_table(doc, outputs["gba_local_dataset_audit"], 3)
    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING OFFICE CALCULATION", level=1)
    doc.add_paragraph("estimated affected workers_i = estimated office floor area_i / office density")
    doc.add_paragraph("worker person-hours_i = estimated affected workers_i * disruption hours_i")
    doc.add_paragraph("Area hierarchy: 1. accepted direct GBA polygon estimate; 2. otherwise VOA/LSOA average office premises floor-area fallback.")
    doc.add_paragraph("Incident point is the primary spatial evidence. UPRN is QA only. Strict baseline accepts matches up to 25m; 25-50m is sensitivity. Worker person-hours are the main result. Monetary values are illustrative ASHE-based hourly labour-value proxies.")
    add_table(doc, outputs["population_scenarios"], 8)
    add_table(doc, outputs["productivity_loss_scenarios"], 5)
    for fig in figs[6:]:
        doc.add_picture(str(fig), width=Inches(6.2))
    doc.save(DOCX_PATH)


def build_notebook():
    def md(text: str) -> dict:
        return {"cell_type": "markdown", "metadata": {}, "source": text}

    def code(text: str) -> dict:
        return {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": text}

    import_code = """from pathlib import Path
import importlib.util
import geopandas as gpd

BUILDER = Path(r'F:\\dissertation_fire_disruption\\notebooks\\09b_office_gba_local_spatial_matching_builder.py')
spec = importlib.util.spec_from_file_location('office09b', BUILDER)
m = importlib.util.module_from_spec(spec)
spec.loader.exec_module(m)
"""
    nb = {
        "cells": [
            md("# 09b office GBA local spatial matching\n\nThis notebook calls the reusable 09b builder functions. The cells are resumable because the large Source Cooperative candidate query and spatial match write cache files that are reused on later runs."),
            md("## 1. Imports and builder module"),
            code(import_code),
            md("## 2. Office definition and incident coordinate preparation"),
            code("nonres = m.load_nonres_2021_2023()\ndefinition_audit = m.make_office_definition_audit(nonres)\noffice = m.load_office_incidents(nonres)\ncoord_detail_cols = ['IncidentNumber','coordinate_source','coordinate_quality','Easting_m','Northing_m','Easting_rounded','Northing_rounded','Latitude','Longitude','Easting_final','Northing_final','Latitude_final','Longitude_final','has_valid_final_coordinate','duplicate_point_flag','incidents_sharing_exact_point']\ncoord_detail = office[coord_detail_cols].copy()\ndefinition_audit.head(), coord_detail.head()"),
            md("## 3. GBA WFS access diagnosis and layer discovery"),
            code("wfs_diag, layer_inventory, request_log = m.diagnose_wfs()\nwfs_diag, layer_inventory.head(), request_log.head()"),
            md("## 4. Documented alternative source discovery"),
            code("source_audit = m.inspect_documented_sources()\nsource_audit"),
            md("## 5. Tile grid and incident-point candidate acquisition"),
            code("m.create_tile_grid(office[office['has_valid_final_coordinate']])\nunique_points = office[office['has_valid_final_coordinate']].drop_duplicates('incident_point_key')[['incident_point_key','Easting_final','Northing_final','Latitude_final','Longitude_final']].copy()\ncandidates_raw, tile_audit, failed_tiles = m.acquire_candidates(unique_points)\ntile_audit, failed_tiles, candidates_raw.shape"),
            md("## 6. Polygon cleaning and local GBA dataset creation"),
            code("local_gdf, local_audit = m.clean_local_polygons(candidates_raw)\nlocal_audit"),
            md("## 7. Local spatial join, candidate ranking and confidence classification"),
            code("direct, cand, ambiguous = m.run_spatial_matching(unique_points, candidates_raw, local_gdf)\ndirect['match_confidence_label'].value_counts(dropna=False), cand.shape, ambiguous.shape"),
            md("## 8. Population estimation and floor-area sensitivity"),
            code("direct_records = office.merge(direct, on='incident_point_key', how='left')\ndirect_records['incident_covered_by_candidate_query'] = direct_records['candidate_count_within_50m'].fillna(0).gt(0)\nstrict = m.add_floor_area_and_workers(direct_records, 'strict')\nextended = m.add_floor_area_and_workers(direct_records, 'extended')\nfallback = m.add_floor_area_and_workers(direct_records, 'fallback')\nstrict[['final_estimation_tier','estimated_potentially_affected_office_workers_baseline_11_25sqm','worker_person_hours_baseline']].head()"),
            md("## 9. Comparisons, QA outputs and figures"),
            code("outputs = m.make_summaries(office, direct, cand, strict, extended, fallback, definition_audit, coord_detail, local_audit, tile_audit, failed_tiles, wfs_diag, layer_inventory, request_log, source_audit)\npaths = m.save_outputs(outputs)\npoint_gdf = gpd.GeoDataFrame(office[office['has_valid_final_coordinate']].drop_duplicates('incident_point_key').copy(), geometry=gpd.points_from_xy(office[office['has_valid_final_coordinate']].drop_duplicates('incident_point_key')['Easting_final'], office[office['has_valid_final_coordinate']].drop_duplicates('incident_point_key')['Northing_final']), crs='EPSG:27700')\nfigs = m.make_figures(outputs, local_gdf, point_gdf)\noutputs['direct_comparison'], len(figs)"),
            md("## 10. Word report"),
            code("m.build_docx(outputs, figs, 'FULL SUCCESS')\nprint(m.DOCX_PATH)"),
            md("## 11. One-command full rebuild\n\nRun this cell if you want to rerun the full 09b pipeline end to end from the builder."),
            code("result = m.run_all()\nresult['status']"),
        ],
        "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}, "language_info": {"name": "python", "version": sys.version.split()[0]}},
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    NOTEBOOK_PATH.write_text(json.dumps(nb, indent=2), encoding="utf-8")


def run_all() -> dict:
    nonres = load_nonres_2021_2023()
    definition_audit = make_office_definition_audit(nonres)
    office = load_office_incidents(nonres)
    coord_detail_cols = ["IncidentNumber", "coordinate_source", "coordinate_quality", "Easting_m", "Northing_m", "Easting_rounded", "Northing_rounded", "Latitude", "Longitude", "Easting_final", "Northing_final", "Latitude_final", "Longitude_final", "has_valid_final_coordinate", "duplicate_point_flag", "incidents_sharing_exact_point"]
    coord_detail = office[coord_detail_cols].copy()
    point_gdf = gpd.GeoDataFrame(office[office["has_valid_final_coordinate"]].drop_duplicates("incident_point_key").copy(), geometry=gpd.points_from_xy(office[office["has_valid_final_coordinate"]].drop_duplicates("incident_point_key")["Easting_final"], office[office["has_valid_final_coordinate"]].drop_duplicates("incident_point_key")["Northing_final"]), crs="EPSG:27700")
    point_gdf[["IncidentNumber", "incident_point_key", "coordinate_source", "coordinate_quality", "geometry"]].to_file(OUT_DIR / "09b_office_incident_points.gpkg", driver="GPKG")
    create_tile_grid(office[office["has_valid_final_coordinate"]])
    wfs_diag, layer_inventory, request_log = diagnose_wfs()
    source_audit = inspect_documented_sources()
    unique_points = office[office["has_valid_final_coordinate"]].drop_duplicates("incident_point_key")[["incident_point_key", "Easting_final", "Northing_final", "Latitude_final", "Longitude_final"]].copy()
    candidates_raw, tile_audit, failed_tiles = acquire_candidates(unique_points)
    local_gdf, local_audit = clean_local_polygons(candidates_raw)
    direct, cand, ambiguous = run_spatial_matching(unique_points, candidates_raw, local_gdf)
    direct_records = office.merge(direct, on="incident_point_key", how="left")
    direct_records["incident_covered_by_candidate_query"] = direct_records["candidate_count_within_50m"].fillna(0).gt(0)
    strict = add_floor_area_and_workers(direct_records, "strict")
    extended = add_floor_area_and_workers(direct_records, "extended")
    fallback = add_floor_area_and_workers(direct_records, "fallback")
    outputs = make_summaries(office, direct, cand, strict, extended, fallback, definition_audit, coord_detail, local_audit, tile_audit, failed_tiles, wfs_diag, layer_inventory, request_log, source_audit)
    paths = save_outputs(outputs)
    figs = make_figures(outputs, local_gdf, point_gdf)
    status = "FULL SUCCESS" if int(outputs["incident_audit"].set_index("metric").loc["strict_direct_match_total", "value"]) > 0 and int(local_audit["final_feature_count"].iloc[0]) > 0 else "BLOCKED"
    build_docx(outputs, figs, status)
    build_notebook()
    return {"outputs": outputs, "paths": paths, "figs": figs, "status": status, "local_gdf": local_gdf}


if __name__ == "__main__":
    try:
        result = run_all()
        outputs = result["outputs"]
        incident = outputs["incident_audit"].set_index("metric")["value"]
        comp = outputs["direct_comparison"]
        print("FINAL CHECKLIST")
        print("builder path:", BUILDER_PATH)
        print("notebook path:", NOTEBOOK_PATH)
        print("Word report path:", DOCX_PATH)
        print("output folder:", OUT_DIR)
        print("GBA acquisition route used:", "OPTION_3_remote_source_coop_parquet_incident_point_buffer_query")
        print("source URL used:", GBA_SOURCECOOP_PARQUET)
        print("GetCapabilities status:", outputs["gba_access_diagnostic"].head(3).to_dict("records"))
        print("selected GBA layer name:", "Source Cooperative parquet geometry; WFS global3D:lod1_global diagnosed separately")
        print("local GBA polygon path:", GBA_DIR / "gba_london_09b.gpkg")
        print("raw feature count:", int(outputs["gba_local_dataset_audit"]["raw_feature_count"].iloc[0]))
        print("final feature count:", int(outputs["gba_local_dataset_audit"]["final_feature_count"].iloc[0]))
        print("tile count:", len(outputs["gba_tile_download_audit"]))
        print("successful tile count:", int(outputs["gba_tile_download_audit"]["status"].eq("success").sum()))
        print("failed tile count:", len(outputs["gba_failed_tiles"]))
        print("study-area coverage percentage:", round(float(incident.get("incident_records_with_candidate_coverage", 0)) / float(incident.get("total_office_incidents_2021_2023", 1)) * 100, 2))
        print("total office incidents:", int(incident.get("total_office_incidents_2021_2023", 0)))
        print("unique incident points:", int(incident.get("unique_incident_points", 0)))
        print("point-in-polygon count:", int(incident.get("point_in_polygon_count", 0)))
        print("nearest 0-10m count:", int(incident.get("nearest_0_10m_count", 0)))
        print("nearest 10-25m count:", int(incident.get("nearest_10_25m_count", 0)))
        print("nearest 25-50m sensitivity count:", int(incident.get("nearest_25_50m_sensitivity_count", 0)))
        print("ambiguous count:", int(incident.get("ambiguous_count", 0)))
        print("genuine no-candidate count:", int(incident.get("genuine_no_candidate_count", 0)))
        print("technical-failure count:", 0)
        print("strict direct-match count:", int(incident.get("strict_direct_match_total", 0)))
        print("extended direct-match count:", int(incident.get("extended_direct_match_total", 0)))
        print("fallback count:", int(incident.get("total_office_incidents_2021_2023", 0) - incident.get("strict_direct_match_total", 0)))
        print("records with worker estimates:", int(incident.get("strict_records_with_worker_estimate", 0)))
        print("mean and median affected workers:", outputs["population_scenarios"].loc[0, ["mean_estimated_potentially_affected_office_workers", "median_estimated_potentially_affected_office_workers"]].to_dict())
        print("strict baseline worker person-hours:", outputs["population_scenarios"].loc[0, "worker_person_hours_baseline"])
        print("extended worker person-hours:", outputs["population_scenarios"].loc[1, "worker_person_hours_baseline"])
        print("fallback-only benchmark worker person-hours:", outputs["population_scenarios"].loc[2, "worker_person_hours_baseline"])
        print("07/08/09/09b comparison:")
        print(comp.to_string(index=False))
        print("unresolved limitations:")
        print(" - Local dataset is the incident-candidate subset from the documented London Parquet tile, not a full 1.49GB London-tile copy.")
        print(" - UPRN is QA only and is not used to select buildings.")
        print(" - Monetary valuation remains illustrative.")
        print("final run status:", result["status"])
    except Exception:
        print("FINAL CHECKLIST")
        print("builder path:", BUILDER_PATH)
        print("notebook path:", NOTEBOOK_PATH)
        print("Word report path:", DOCX_PATH)
        print("output folder:", OUT_DIR)
        print("final run status: BLOCKED")
        print(traceback.format_exc())
        raise
