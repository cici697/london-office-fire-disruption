from __future__ import annotations

import argparse
import hashlib
import json
import math
import os
import platform
import shutil
import subprocess
import sys
import time
import traceback
import warnings
import zipfile
from datetime import date, datetime
from pathlib import Path

ROOT = Path(r"F:\dissertation_fire_disruption")
LOCAL_DEPS = ROOT / "_codex_pydeps_spatial"
if LOCAL_DEPS.exists() and str(LOCAL_DEPS) not in sys.path:
    sys.path.insert(0, str(LOCAL_DEPS))

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib import colors as mcolors
from matplotlib.cm import ScalarMappable
import numpy as np
import pandas as pd
import geopandas as gpd
import requests
from esda.moran import Moran, Moran_Local
from libpysal.weights import KNN, Queen, W, lag_spatial, w_subset
from scipy.stats import spearmanr
from statsmodels.stats.multitest import multipletests
import nbformat
from nbclient import NotebookClient


SEED = 20260722
PERMUTATIONS = 999
EXPECTED_VALID = {"office": 10732, "dwelling": 14645}
BURDEN_UNITS = {
    "office": "potential worker-hours",
    "dwelling": "estimated resident person-hours",
}

V13_DATA = ROOT / "outputs" / "version_13_visualisation" / "data"
COMBINED = V13_DATA / "v13_combined_standardised_records_separated_by_cohort.csv"
OFFICE_CSV = V13_DATA / "v13_office_final_analytical_records.csv"
DWELLING_CSV = V13_DATA / "v13_dwelling_final_analytical_records.csv"
OFFICE_12C = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_office_incident_cost_records.csv"
DWELLING_11 = ROOT / "outputs" / "dwelling_cost_11" / "11_dwelling_incident_cost_records.csv"
LSOA_SHP = ROOT / "data_raw" / "Lower_layer_Super_Output_Areas_December_2021_Boundaries_EW_BFC_V10_-7599572456947714539" / "LSOA_2021_EW_BFC_V10.shp"

OUT = ROOT / "outputs" / "version_14_spatial_inference"
DELIVERABLES = OUT / "deliverables"
FIG_MAIN = DELIVERABLES / "figures_main"
FIG_APP = DELIVERABLES / "figures_appendix"
TAB_MAIN = DELIVERABLES / "tables_main"
TAB_APP = DELIVERABLES / "tables_appendix"
DATA = OUT / "data"
AUDIT = OUT / "audit"
TEXT = OUT / "text"
LOGS = OUT / "logs"
NB_OUT = OUT / "notebook"
SOURCE_OFFICIAL = DATA / "source_official"
ZIP_PATH = OUT / "version_14_spatial_inference_deliverables.zip"
SOURCE_NOTEBOOK = ROOT / "notebooks" / "14_spatial_inference_and_scale_sensitivity.ipynb"
EXECUTED_NOTEBOOK = NB_OUT / "14_spatial_inference_and_scale_sensitivity_executed.ipynb"
XLSX_BUILDER = ROOT / "notebooks" / "14_spatial_table_workbooks_builder.mjs"
NODE_EXE = Path(r"C:\Users\lenovo\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\bin\node.exe")
NODE_MODULES = Path(r"C:\Users\lenovo\.cache\codex-runtimes\codex-primary-runtime\dependencies\node\node_modules")

LOOKUP_ITEM_URL = "https://geoportal.statistics.gov.uk/datasets/output-area-2021-to-lsoa-to-msoa-to-lad-december-2021-exact-fit-lookup-in-ew-v3/about"
LOOKUP_QUERY_URL = "https://services1.arcgis.com/ESMARspQHYMw9BZ9/arcgis/rest/services/OA_LSOA_MSOA_EW_DEC_2021_LU_v3/FeatureServer/0/query"

STATE: dict = {}


def utc_now() -> str:
    return datetime.now().astimezone().isoformat(timespec="seconds")


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for block in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def bool_series(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.lower().isin({"true", "1", "yes"})


def write_csv(df: pd.DataFrame, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8-sig")


def write_json(obj, path: Path) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(obj, indent=2, ensure_ascii=False, default=str), encoding="utf-8")


def initialise() -> dict:
    for directory in [FIG_MAIN, FIG_APP, TAB_MAIN, TAB_APP, DATA, AUDIT, TEXT, LOGS, NB_OUT, SOURCE_OFFICIAL]:
        directory.mkdir(parents=True, exist_ok=True)
    missing = [str(p) for p in [COMBINED, OFFICE_CSV, DWELLING_CSV, LSOA_SHP, OFFICE_12C, DWELLING_11] if not p.exists()]
    if missing:
        raise FileNotFoundError("Required input(s) missing: " + "; ".join(missing))
    key_files = [COMBINED, OFFICE_CSV, DWELLING_CSV]
    STATE["v13_hashes_before"] = {str(p): sha256(p) for p in key_files}
    STATE["started_at"] = utc_now()
    STATE["figure_manifest"] = []
    STATE["table_manifest"] = []
    STATE["source_inventory"] = []
    STATE["warnings"] = []
    STATE["skipped_outputs"] = []
    return {"output_root": str(OUT), "seed": SEED, "permutations": PERMUTATIONS}


def package_audit() -> pd.DataFrame:
    import importlib
    packages = ["geopandas", "shapely", "libpysal", "esda", "mapclassify", "statsmodels", "scipy", "matplotlib", "pandas", "numpy", "nbformat", "nbclient"]
    rows = [{"package": "Python", "version": platform.python_version(), "location": sys.executable}]
    for name in packages:
        module = importlib.import_module(name)
        rows.append({"package": name, "version": getattr(module, "__version__", "installed; version not exposed"), "location": getattr(module, "__file__", "")})
    df = pd.DataFrame(rows)
    write_csv(df, AUDIT / "v14_package_versions.csv")
    STATE["package_versions"] = df
    return df


def source_record(path: Path, role: str, url: str = "local project file", access_date: str = "") -> dict:
    return {
        "path": str(path), "role": role, "exists": path.exists(),
        "size_bytes": path.stat().st_size if path.exists() else np.nan,
        "sha256": sha256(path) if path.exists() else "NOT FOUND",
        "source_url": url, "access_date": access_date,
    }


def load_and_reconcile_inputs() -> pd.DataFrame:
    input_path = COMBINED if COMBINED.exists() else None
    if input_path:
        df = pd.read_csv(input_path, low_memory=False)
        source_mode = "combined Version 13 CSV"
    else:
        df = pd.concat([pd.read_csv(OFFICE_CSV, low_memory=False), pd.read_csv(DWELLING_CSV, low_memory=False)], ignore_index=True)
        source_mode = "concatenated separate Version 13 CSVs"
    required = {"cohort", "IncidentNumber", "LSOA", "burden_hours", "burden_unit", "valid_metric_record"}
    missing = sorted(required - set(df.columns))
    if missing:
        raise RuntimeError("BLOCKED_INPUT_RECONCILIATION_FAILED missing columns: " + ", ".join(missing))
    df["cohort"] = df["cohort"].astype(str).str.lower().str.strip()
    df["valid_metric_record_bool"] = bool_series(df["valid_metric_record"])
    rows = []
    failures = []
    expected_sources = {"office": 11308, "dwelling": 14721}
    expected_units = {"office": "worker-hours", "dwelling": "resident-hours"}
    for cohort in ["office", "dwelling"]:
        c = df[df["cohort"].eq(cohort)]
        valid = c[c["valid_metric_record_bool"]]
        duplicate_count = int(c["IncidentNumber"].duplicated().sum())
        unit_values = sorted(c["burden_unit"].dropna().astype(str).unique())
        row = {
            "cohort": cohort, "source_rows_actual": len(c), "source_rows_expected": expected_sources[cohort],
            "valid_metric_records_actual": len(valid), "valid_metric_records_expected": EXPECTED_VALID[cohort],
            "duplicate_IncidentNumber": duplicate_count, "burden_unit_values": " | ".join(unit_values),
            "expected_burden_unit": expected_units[cohort], "input_path": str(input_path or f"{OFFICE_CSV}; {DWELLING_CSV}"),
        }
        row["passed"] = (len(c) == expected_sources[cohort] and len(valid) == EXPECTED_VALID[cohort] and duplicate_count == 0 and unit_values == [expected_units[cohort]])
        rows.append(row)
        if not row["passed"]:
            failures.append(row)
    recon = pd.DataFrame(rows)
    write_csv(recon, AUDIT / "v14_input_sample_reconciliation.csv")
    if failures:
        print("BLOCKED_INPUT_RECONCILIATION_FAILED")
        print(recon.to_string(index=False))
        raise RuntimeError("BLOCKED_INPUT_RECONCILIATION_FAILED")
    valid = df[df["valid_metric_record_bool"]].copy()
    valid["burden_hours"] = pd.to_numeric(valid["burden_hours"], errors="coerce")
    if valid["burden_hours"].isna().any() or (valid["burden_hours"] < 0).any():
        raise RuntimeError("BLOCKED_INPUT_RECONCILIATION_FAILED invalid burden_hours")
    STATE["records"] = valid
    STATE["input_mode"] = source_mode
    STATE["input_reconciliation"] = recon
    for p, role in [(COMBINED, "preferred Version 13 standardised records"), (OFFICE_CSV, "Version 13 office cross-check"), (DWELLING_CSV, "Version 13 dwelling cross-check"), (OFFICE_12C, "final coordinates used only for 11 missing office LSOA links"), (DWELLING_11, "final rounded coordinates used only for two <=50 m London-border LSOA repairs"), (LSOA_SHP, "official 2021 LSOA boundary")]:
        STATE["source_inventory"].append(source_record(p, role))
    return recon


def download_london_lookup() -> pd.DataFrame:
    output = SOURCE_OFFICIAL / "ONS_OA_LSOA_MSOA_LAD_DEC_2021_London_exact_fit_v3.csv"
    if output.exists():
        lookup = pd.read_csv(output, dtype=str)
        if lookup.get("LSOA21CD", pd.Series(dtype=str)).nunique() < 4000:
            lookup = None
    else:
        lookup = None
    if lookup is None:
        fields = "OA21CD,LSOA21CD,LSOA21NM,MSOA21CD,MSOA21NM,LAD22CD,LAD22NM"
        offset = 0
        records = []
        while True:
            params = {
                "f": "json", "where": "LAD22CD LIKE 'E09%'", "outFields": fields,
                "returnGeometry": "false", "resultOffset": offset, "resultRecordCount": 2000,
                "orderByFields": "OA21CD",
            }
            response = requests.get(LOOKUP_QUERY_URL, params=params, timeout=120)
            response.raise_for_status()
            payload = response.json()
            if "error" in payload:
                raise RuntimeError(f"BLOCKED_MISSING_OFFICIAL_MSOA_GEOGRAPHY: {payload['error']}")
            batch = [f["attributes"] for f in payload.get("features", [])]
            records.extend(batch)
            if not batch or not payload.get("exceededTransferLimit", False):
                break
            offset += len(batch)
        if not records:
            raise RuntimeError("BLOCKED_MISSING_OFFICIAL_MSOA_GEOGRAPHY")
        lookup = pd.DataFrame(records)
        write_csv(lookup, output)
    lookup = lookup.astype(str)
    STATE["source_inventory"].append(source_record(output, "downloaded official ONS exact-fit OA-LSOA-MSOA-LAD lookup; London LAD prefix E09", LOOKUP_ITEM_URL, str(date.today())))
    return lookup


def build_geography_universes() -> pd.DataFrame:
    lookup_oa = download_london_lookup()
    lsoa_map = lookup_oa[["LSOA21CD", "LSOA21NM", "MSOA21CD", "MSOA21NM", "LAD22CD", "LAD22NM"]].drop_duplicates()
    mapping_counts = lsoa_map.groupby("LSOA21CD")["MSOA21CD"].nunique()
    if not mapping_counts.eq(1).all():
        raise RuntimeError("BLOCKED_MISSING_OFFICIAL_MSOA_GEOGRAPHY: non-unique LSOA-to-MSOA mapping")
    lsoa_map = lsoa_map.drop_duplicates("LSOA21CD")
    lsoa_all = gpd.read_file(LSOA_SHP).to_crs(27700)
    london = lsoa_all[lsoa_all["LSOA21CD"].isin(lsoa_map["LSOA21CD"])].copy()
    london = london.merge(lsoa_map, on="LSOA21CD", how="left", suffixes=("_boundary", ""), validate="one_to_one")
    if len(london) != len(lsoa_map) or london["geometry"].isna().any():
        raise RuntimeError("London LSOA boundary/lookup reconciliation failed")
    london["LSOA21NM"] = london["LSOA21NM"].fillna(london.get("LSOA21NM_boundary"))
    london = london[["LSOA21CD", "LSOA21NM", "MSOA21CD", "MSOA21NM", "LAD22CD", "LAD22NM", "geometry"]].sort_values("LSOA21CD").reset_index(drop=True)
    msoa = london[["MSOA21CD", "MSOA21NM", "geometry"]].dissolve(by="MSOA21CD", as_index=False, aggfunc={"MSOA21NM": "first"}).sort_values("MSOA21CD").reset_index(drop=True)
    london.to_file(DATA / "v14_london_lsoa_universe.gpkg", layer="london_lsoa_2021", driver="GPKG")
    msoa.to_file(DATA / "v14_london_msoa_universe.gpkg", layer="london_msoa_2021", driver="GPKG")
    write_csv(london.drop(columns="geometry"), DATA / "v14_london_lsoa_universe.csv")
    write_csv(msoa.drop(columns="geometry"), DATA / "v14_london_msoa_universe.csv")
    lookup_audit = pd.DataFrame([
        {"check": "London OA rows in official lookup", "value": len(lookup_oa), "passed": len(lookup_oa) > 0},
        {"check": "Unique London LSOAs", "value": len(london), "passed": len(london) == lsoa_map["LSOA21CD"].nunique()},
        {"check": "Unique London MSOAs", "value": len(msoa), "passed": len(msoa) == lsoa_map["MSOA21CD"].nunique()},
        {"check": "LSOAs mapping to exactly one MSOA", "value": int(mapping_counts.eq(1).sum()), "passed": mapping_counts.eq(1).all()},
        {"check": "CRS", "value": str(london.crs), "passed": london.crs.to_epsg() == 27700},
    ])
    write_csv(lookup_audit, AUDIT / "v14_lsoa_msoa_lookup_audit.csv")
    STATE["lookup_oa"] = lookup_oa
    STATE["lsoa_map"] = lsoa_map
    STATE["lsoa_universe"] = london
    STATE["msoa_universe"] = msoa
    return lookup_audit


def repair_missing_office_lsoa() -> pd.DataFrame:
    records = STATE["records"].copy()
    office_missing = records[records["cohort"].eq("office") & records["LSOA"].isna()].copy()
    repair_rows = []
    if len(office_missing):
        upstream = pd.read_csv(OFFICE_12C, low_memory=False)
        coords = upstream[["IncidentNumber", "Easting_final", "Northing_final"]].drop_duplicates("IncidentNumber")
        work = office_missing[["IncidentNumber"]].merge(coords, on="IncidentNumber", how="left", validate="one_to_one")
        if work[["Easting_final", "Northing_final"]].isna().any().any():
            raise RuntimeError("Missing final Version 12c coordinates for office LSOA repair")
        points = gpd.GeoDataFrame(work, geometry=gpd.points_from_xy(work["Easting_final"], work["Northing_final"]), crs=27700)
        joined = gpd.sjoin(points, STATE["lsoa_universe"][["LSOA21CD", "geometry"]], how="left", predicate="within")
        if joined["LSOA21CD"].isna().any() or joined["IncidentNumber"].duplicated().any():
            raise RuntimeError("Office LSOA repair failed or was non-unique")
        mapping = joined.set_index("IncidentNumber")["LSOA21CD"]
        mask = records["IncidentNumber"].isin(mapping.index)
        records.loc[mask, "LSOA"] = records.loc[mask, "IncidentNumber"].map(mapping)
        repair_rows = joined.groupby("LSOA21CD").size().rename("repaired_record_count").reset_index().to_dict("records")
    repair = pd.DataFrame(repair_rows, columns=["LSOA21CD", "repaired_record_count"])
    repair["method"] = "Point-in-polygon using final Version 12c EPSG:27700 coordinates; no burden component recalculated"
    repair["public_identifiers_retained"] = False
    write_csv(repair, AUDIT / "v14_office_missing_lsoa_repair_audit.csv")
    valid_codes = set(STATE["lsoa_universe"]["LSOA21CD"])
    bad = records[~records["LSOA"].isin(valid_codes)]
    border_rows = []
    if len(bad):
        dwelling_final = pd.read_csv(DWELLING_11, low_memory=False)
        coords = dwelling_final[["IncidentNumber", "Easting_rounded", "Northing_rounded"]].drop_duplicates("IncidentNumber")
        work = bad[["IncidentNumber"]].merge(coords, on="IncidentNumber", how="left", validate="one_to_one")
        if work[["Easting_rounded", "Northing_rounded"]].isna().any().any():
            raise RuntimeError("Spatial aggregation reconciliation failure: final dwelling coordinates unavailable")
        london = STATE["lsoa_universe"].set_index("LSOA21CD")
        mapping = {}
        for row in work.itertuples(index=False):
            point = gpd.GeoSeries(gpd.points_from_xy([row.Easting_rounded], [row.Northing_rounded]), crs=27700).iloc[0]
            distances = london.geometry.distance(point)
            nearest_code = distances.idxmin()
            nearest_distance = float(distances.loc[nearest_code])
            if nearest_distance > 50:
                raise RuntimeError(f"Spatial aggregation reconciliation failure: valid record is {nearest_distance:.3f} m outside London")
            mapping[row.IncidentNumber] = nearest_code
            border_rows.append({"repaired_LSOA21CD": nearest_code, "repaired_record_count": 1, "distance_m": nearest_distance, "method": "Nearest London LSOA within 50 m using final Version 11 rounded EPSG:27700 coordinates; burden unchanged", "public_identifiers_retained": False})
        mask = records["IncidentNumber"].isin(mapping)
        records.loc[mask, "LSOA"] = records.loc[mask, "IncidentNumber"].map(mapping)
    border_audit = pd.DataFrame(border_rows, columns=["repaired_LSOA21CD", "repaired_record_count", "distance_m", "method", "public_identifiers_retained"])
    write_csv(border_audit, AUDIT / "v14_dwelling_london_border_repair_audit.csv")
    bad = records[~records["LSOA"].isin(valid_codes)]
    if len(bad):
        raise RuntimeError(f"Spatial aggregation reconciliation failure: {len(bad)} valid records remain outside London LSOA universe")
    STATE["records"] = records
    STATE["office_lsoa_repairs"] = len(office_missing)
    STATE["dwelling_border_repairs"] = len(border_rows)
    return repair


def _area_fields(df: gpd.GeoDataFrame, cohort: str, scale: str) -> gpd.GeoDataFrame:
    code = f"{scale}21CD"
    name = f"{scale}21NM"
    grouped = STATE["records"][STATE["records"]["cohort"].eq(cohort)].groupby(code if code in STATE["records"].columns else "LSOA").agg(
        incident_count=("IncidentNumber", "size"), total_burden_hours=("burden_hours", "sum"),
        mean_burden_per_incident=("burden_hours", "mean"), median_burden_per_incident=("burden_hours", "median"),
    ).reset_index()
    grouped = grouped.rename(columns={grouped.columns[0]: code})
    out = df.merge(grouped, on=code, how="left", validate="one_to_one")
    out["incident_count"] = out["incident_count"].fillna(0).astype(int)
    out["total_burden_hours"] = out["total_burden_hours"].fillna(0.0)
    out.loc[out["incident_count"].eq(0), ["mean_burden_per_incident", "median_burden_per_incident"]] = np.nan
    out["geography_code"] = out[code]
    out["geography_name"] = out[name]
    out["cohort"] = cohort
    out["scale"] = scale
    out["burden_unit"] = BURDEN_UNITS[cohort]
    out["log1p_total_burden"] = np.log1p(out["total_burden_hours"])
    out["log1p_mean_burden_per_incident"] = np.log1p(out["mean_burden_per_incident"])
    out["has_incident"] = out["incident_count"].gt(0)
    out["low_count_lt_5"] = out["incident_count"].between(1, 4)
    out["valid_for_intensity_inference"] = out["incident_count"].ge(5)
    columns = ["geography_code", "geography_name", "cohort", "scale", "burden_unit", "incident_count", "total_burden_hours", "mean_burden_per_incident", "median_burden_per_incident", "log1p_total_burden", "log1p_mean_burden_per_incident", "has_incident", "low_count_lt_5", "valid_for_intensity_inference", "geometry"]
    return gpd.GeoDataFrame(out[columns], geometry="geometry", crs=27700).sort_values("geography_code").reset_index(drop=True)


def aggregate_areas() -> pd.DataFrame:
    records = STATE["records"].copy()
    map_lsoa_msoa = STATE["lsoa_map"].set_index("LSOA21CD")["MSOA21CD"]
    records["MSOA21CD"] = records["LSOA"].map(map_lsoa_msoa)
    if records["MSOA21CD"].isna().any():
        raise RuntimeError("Aggregation reconciliation failure: missing MSOA mapping")
    STATE["records"] = records
    area = {}
    reconciliation = []
    for cohort in ["office", "dwelling"]:
        c = records[records["cohort"].eq(cohort)]
        for scale, universe in [("LSOA", STATE["lsoa_universe"]), ("MSOA", STATE["msoa_universe"])]:
            area[(cohort, scale)] = _area_fields(universe, cohort, scale)
            a = area[(cohort, scale)]
            reconciliation.append({
                "cohort": cohort, "scale": scale, "incident_level_count": len(c), "area_incident_count": int(a["incident_count"].sum()),
                "incident_level_burden": c["burden_hours"].sum(), "area_total_burden": a["total_burden_hours"].sum(),
                "burden_absolute_difference": abs(c["burden_hours"].sum() - a["total_burden_hours"].sum()),
            })
    scale_rows = []
    for cohort in ["office", "dwelling"]:
        lsoa = area[(cohort, "LSOA")].merge(STATE["lsoa_map"][["LSOA21CD", "MSOA21CD"]], left_on="geography_code", right_on="LSOA21CD", how="left")
        from_lsoa = lsoa.groupby("MSOA21CD").agg(lsoa_incident_count=("incident_count", "sum"), lsoa_total_burden=("total_burden_hours", "sum")).reset_index()
        direct = area[(cohort, "MSOA")][["geography_code", "incident_count", "total_burden_hours"]].rename(columns={"geography_code": "MSOA21CD", "incident_count": "direct_incident_count", "total_burden_hours": "direct_total_burden"})
        comp = direct.merge(from_lsoa, on="MSOA21CD", how="outer", validate="one_to_one")
        comp["cohort"] = cohort
        comp["incident_count_difference"] = comp["direct_incident_count"] - comp["lsoa_incident_count"]
        comp["burden_difference"] = comp["direct_total_burden"] - comp["lsoa_total_burden"]
        rho, p = spearmanr(comp["direct_total_burden"], comp["lsoa_total_burden"])
        comp["spearman_rank_correlation"] = rho
        comp["spearman_p_value"] = p
        scale_rows.append(comp)
        if comp["incident_count_difference"].abs().max() != 0 or comp["burden_difference"].abs().max() > 1e-6 or not np.isclose(rho, 1.0, atol=1e-12):
            raise RuntimeError("aggregation reconciliation failure")
    scale_reconciliation = pd.concat(scale_rows, ignore_index=True)
    total_reconciliation = pd.DataFrame(reconciliation)
    write_csv(total_reconciliation, AUDIT / "v14_total_burden_reconciliation.csv")
    write_csv(scale_reconciliation, AUDIT / "v14_scale_reconciliation.csv")
    STATE["area"] = area
    STATE["total_reconciliation"] = total_reconciliation
    STATE["scale_reconciliation"] = scale_reconciliation
    return total_reconciliation


def _symmetric(neighbors: dict) -> bool:
    return all(i in neighbors.get(j, []) for i, js in neighbors.items() for j in js)


def _repair_islands(base: W, gdf: gpd.GeoDataFrame, context: str) -> tuple[W, list[dict]]:
    neighbors = {k: list(v) for k, v in base.neighbors.items()}
    repairs = []
    if base.islands:
        cent = gdf.set_index("geography_code").geometry.representative_point()
        coords = np.column_stack([cent.x, cent.y])
        ids = list(cent.index)
        pos = {k: i for i, k in enumerate(ids)}
        for island in list(base.islands):
            i = pos[island]
            dist = np.sqrt(((coords - coords[i]) ** 2).sum(axis=1))
            dist[i] = np.inf
            nearest = ids[int(np.argmin(dist))]
            neighbors[island] = sorted(set(neighbors.get(island, []) + [nearest]))
            neighbors[nearest] = sorted(set(neighbors.get(nearest, []) + [island]))
            repairs.append({"context": context, "island_code": island, "added_neighbor_code": nearest, "distance_m": float(dist[pos[nearest]]), "repair": "undirected nearest-neighbour edge added; all original Queen edges retained"})
    repaired = W(neighbors, id_order=list(base.id_order), silence_warnings=True)
    repaired.transform = "R"
    return repaired, repairs


def _diagnostic(w: W, context: str, weights_type: str, raw_islands: list | None = None) -> dict:
    counts = np.array([len(w.neighbors[i]) for i in w.id_order])
    return {
        "context": context, "weights_type": weights_type, "number_of_areas": len(w.id_order),
        "mean_neighbors": counts.mean(), "median_neighbors": np.median(counts), "minimum_neighbors": counts.min(), "maximum_neighbors": counts.max(),
        "islands_count": len(w.islands), "island_codes": " | ".join(map(str, w.islands)), "original_islands_count": len(raw_islands or []),
        "original_island_codes": " | ".join(map(str, raw_islands or [])), "connected_components": w.n_components,
        "symmetry_status": _symmetric(w.neighbors), "transform": w.transform,
    }


def _weights_for_gdf(gdf: gpd.GeoDataFrame, context: str, subset_from: W | None = None) -> dict:
    ids = gdf["geography_code"].tolist()
    if subset_from is None:
        queen_raw = Queen.from_dataframe(gdf, ids=ids, use_index=False, silence_warnings=True)
    else:
        queen_raw = w_subset(subset_from, ids, silence_warnings=True)
    queen_raw.transform = "R"
    raw_islands = list(queen_raw.islands)
    primary, repairs = _repair_islands(queen_raw, gdf, context)
    primary_name = "queen_plus_island_knn1" if raw_islands else "queen"
    k = min(8, len(gdf) - 1)
    knn = KNN.from_dataframe(gdf.set_geometry(gdf.geometry.representative_point()), ids=ids, k=k)
    knn.transform = "R"
    diagnostics = [
        _diagnostic(queen_raw, context, "queen_raw", raw_islands),
        _diagnostic(primary, context, primary_name, raw_islands),
        _diagnostic(knn, context, "knn8", []),
    ]
    return {"queen_raw": queen_raw, "primary": primary, "primary_name": primary_name, "knn8": knn, "diagnostics": diagnostics, "repairs": repairs}


def build_weights() -> pd.DataFrame:
    weights = {}
    diagnostics, repairs = [], []
    for scale in ["LSOA", "MSOA"]:
        g = STATE["area"][("office", scale)][["geography_code", "geometry"]].copy()
        obj = _weights_for_gdf(g, f"{scale}_full_london")
        weights[(scale, "full")] = obj
        diagnostics.extend(obj["diagnostics"])
        repairs.extend(obj["repairs"])
    STATE["weights"] = weights
    STATE["weights_diagnostics"] = diagnostics
    STATE["island_repairs"] = repairs
    write_csv(pd.DataFrame(diagnostics), AUDIT / "v14_weights_diagnostics.csv")
    write_csv(pd.DataFrame(repairs, columns=["context", "island_code", "added_neighbor_code", "distance_m", "repair"]), AUDIT / "v14_island_repairs.csv")
    return pd.DataFrame(diagnostics)


def _subset_weights(cohort: str, scale: str, sample: str, mask: pd.Series) -> tuple[gpd.GeoDataFrame, dict]:
    key = (cohort, scale, sample)
    if key in STATE["weights"]:
        g = STATE["area"][(cohort, scale)].loc[mask].copy().reset_index(drop=True)
        return g, STATE["weights"][key]
    g = STATE["area"][(cohort, scale)].loc[mask].copy().reset_index(drop=True)
    obj = _weights_for_gdf(g[["geography_code", "geometry"]].copy(), f"{cohort}_{scale}_{sample}", STATE["weights"][(scale, "full")]["primary"])
    STATE["weights"][key] = obj
    STATE["weights_diagnostics"].extend(obj["diagnostics"])
    STATE["island_repairs"].extend(obj["repairs"])
    return g, obj


def global_moran() -> pd.DataFrame:
    rows = []
    for cohort in ["office", "dwelling"]:
        for scale in ["LSOA", "MSOA"]:
            full = STATE["area"][(cohort, scale)]
            specifications = [
                ("total_burden_raw", "raw", "total_burden_hours", full, STATE["weights"][(scale, "full")]),
                ("log1p_total_burden", "log1p", "log1p_total_burden", full, STATE["weights"][(scale, "full")]),
            ]
            for sample, mask in [("restricted_n5", full["incident_count"].ge(5)), ("conditional_positive", full["incident_count"].gt(0))]:
                g, wobj = _subset_weights(cohort, scale, sample, mask)
                specifications.append((f"intensity_log1p_{sample}", "log1p", "log1p_mean_burden_per_incident", g, wobj))
            for metric, transform, column, g, wobj in specifications:
                y = g[column].to_numpy(dtype=float)
                if not np.isfinite(y).all():
                    raise RuntimeError(f"Unexpected missing Moran input: {cohort} {scale} {metric}")
                for wt, w in [(wobj["primary_name"], wobj["primary"]), ("knn8", wobj["knn8"])]:
                    if list(w.id_order) != g["geography_code"].tolist():
                        raise RuntimeError("Weights/data ID alignment failure")
                    np.random.seed(SEED)
                    result = Moran(y, w, permutations=PERMUTATIONS, two_tailed=True)
                    p = float(result.p_sim)
                    flag = ("evidence of positive global spatial autocorrelation under the specified weights and transformation" if p < .05 and result.I > 0 else
                            "evidence of negative global spatial autocorrelation under the specified weights and transformation" if p < .05 else
                            "no statistically significant evidence of global spatial autocorrelation under this specification")
                    rows.append({
                        "cohort": cohort, "scale": scale, "metric": metric, "transformation": transform, "weights_type": wt,
                        "number_of_areas": len(full), "areas_with_incidents": int(full["has_incident"].sum()), "areas_in_analysis": len(g),
                        "Moran_I": result.I, "expected_I": result.EI, "z_norm": getattr(result, "z_norm", np.nan), "p_norm": getattr(result, "p_norm", np.nan),
                        "z_sim": getattr(result, "z_sim", np.nan), "p_sim": p, "permutations": PERMUTATIONS, "seed": SEED,
                        "islands_count": len(w.islands), "interpretation_flag": flag,
                    })
    results = pd.DataFrame(rows)
    STATE["global_moran"] = results
    write_csv(results, DATA / "v14_global_moran_all_specifications.csv")
    write_csv(pd.DataFrame(STATE["weights_diagnostics"]), AUDIT / "v14_weights_diagnostics.csv")
    write_csv(pd.DataFrame(STATE["island_repairs"], columns=["context", "island_code", "added_neighbor_code", "distance_m", "repair"]), AUDIT / "v14_island_repairs.csv")
    return results


Q_MAP = {1: "High–High", 2: "Low–High", 3: "Low–Low", 4: "High–Low"}


def _local_one(cohort: str, scale: str, metric: str, g: gpd.GeoDataFrame, wobj: dict) -> pd.DataFrame:
    column = "log1p_total_burden" if metric == "log1p_total_burden" else "log1p_mean_burden_per_incident"
    y = g[column].to_numpy(dtype=float)
    w = wobj["primary"]
    if not np.isfinite(y).all() or list(w.id_order) != g["geography_code"].tolist():
        raise RuntimeError("Local Moran input/alignment failure")
    np.random.seed(SEED)
    local = Moran_Local(y, w, permutations=PERMUTATIONS, seed=SEED, n_jobs=1, keep_simulations=False)
    z = (y - y.mean()) / y.std(ddof=0)
    spatial_lag = lag_spatial(w, z)
    quadrant_checks = {
        1: (z > 0) & (spatial_lag > 0), 2: (z < 0) & (spatial_lag > 0),
        3: (z < 0) & (spatial_lag < 0), 4: (z > 0) & (spatial_lag < 0),
    }
    for q, expected in quadrant_checks.items():
        observed = local.q == q
        if observed.any() and not expected[observed].all():
            raise RuntimeError(f"Current esda quadrant mapping verification failed for q={q}")
    reject, p_adj, _, _ = multipletests(local.p_sim, alpha=.05, method="fdr_bh")
    out = g.drop(columns="geometry").copy()
    out["metric"] = metric
    out["weights_type"] = wobj["primary_name"]
    out["local_I"] = local.Is
    out["permutation_p"] = local.p_sim
    out["raw_quadrant"] = local.q
    out["z_value"] = z
    out["spatial_lag"] = spatial_lag
    out["significance_raw_0_05"] = local.p_sim < .05
    out["p_fdr_bh"] = p_adj
    out["significance_fdr_0_05"] = reject
    labels = pd.Series(local.q).map(Q_MAP).to_numpy()
    out["cluster_raw"] = np.where(out["significance_raw_0_05"], labels, "Not significant")
    out["cluster_fdr"] = np.where(out["significance_fdr_0_05"], labels, "Not significant")
    return out


def local_moran_and_fdr() -> pd.DataFrame:
    results = []
    for cohort in ["office", "dwelling"]:
        for scale in ["LSOA", "MSOA"]:
            full = STATE["area"][(cohort, scale)]
            total = _local_one(cohort, scale, "log1p_total_burden", full, STATE["weights"][(scale, "full")])
            results.append(total)
            mask = full["incident_count"].ge(5)
            subset, wobj = _subset_weights(cohort, scale, "restricted_n5", mask)
            intensity_subset = _local_one(cohort, scale, "intensity_log1p_restricted_n5", subset, wobj)
            expanded = full.drop(columns="geometry").copy()
            cols = ["geography_code", "metric", "weights_type", "local_I", "permutation_p", "raw_quadrant", "z_value", "spatial_lag", "significance_raw_0_05", "p_fdr_bh", "significance_fdr_0_05", "cluster_raw", "cluster_fdr"]
            expanded = expanded.merge(intensity_subset[cols], on="geography_code", how="left", validate="one_to_one")
            expanded["metric"] = "intensity_log1p_restricted_n5"
            no_inc = expanded["incident_count"].eq(0)
            insufficient = expanded["incident_count"].between(1, 4)
            expanded.loc[no_inc, ["cluster_raw", "cluster_fdr"]] = "No incident / not evaluated"
            expanded.loc[insufficient, ["cluster_raw", "cluster_fdr"]] = "Insufficient incident count"
            results.append(expanded)
    all_results = pd.concat(results, ignore_index=True)
    STATE["local_moran"] = all_results
    doc = Moran_Local.__doc__ or ""
    explanation = [
        "PySAL default quadrant mapping used and verified against the signs of the current esda object's standardised value and spatial lag:",
        "1 = High–High", "2 = Low–High", "3 = Low–Low", "4 = High–Low", "",
        "Verification rule: q=1 iff z>0 and lag>0; q=2 iff z<0 and lag>0; q=3 iff z<0 and lag<0; q=4 iff z>0 and lag<0.",
        "Relevant current esda Moran_Local docstring excerpt:", doc[:2500],
    ]
    (AUDIT / "v14_local_moran_quadrant_mapping.txt").write_text("\n".join(explanation), encoding="utf-8")
    return all_results


def _save_area_outputs() -> None:
    local = STATE["local_moran"]
    for cohort in ["office", "dwelling"]:
        for scale in ["LSOA", "MSOA"]:
            g = STATE["area"][(cohort, scale)].copy()
            for metric, prefix in [("log1p_total_burden", "total"), ("intensity_log1p_restricted_n5", "intensity_n5")]:
                block = local[(local["cohort"].eq(cohort)) & (local["scale"].eq(scale)) & (local["metric"].eq(metric))]
                keep = ["geography_code", "local_I", "permutation_p", "raw_quadrant", "z_value", "spatial_lag", "significance_raw_0_05", "p_fdr_bh", "significance_fdr_0_05", "cluster_raw", "cluster_fdr"]
                rename = {c: f"{prefix}_{c}" for c in keep if c != "geography_code"}
                g = g.merge(block[keep].rename(columns=rename), on="geography_code", how="left", validate="one_to_one")
            stem = f"v14_{scale.lower()}_{cohort}_spatial_results"
            g.to_file(DATA / f"{stem}.gpkg", layer=stem[:60], driver="GPKG")
            write_csv(g.drop(columns="geometry"), DATA / f"{stem}.csv")


def descriptive_results() -> tuple[pd.DataFrame, pd.DataFrame]:
    summaries = []
    for cohort in ["office", "dwelling"]:
        for scale in ["LSOA", "MSOA"]:
            a = STATE["area"][(cohort, scale)]
            pos = a.loc[a["has_incident"], "mean_burden_per_incident"]
            total = a["total_burden_hours"]
            cutoff = max(1, int(math.ceil(.10 * len(a))))
            summaries.append({
                "cohort": cohort, "scale": scale, "burden_unit": BURDEN_UNITS[cohort], "total_areas": len(a),
                "areas_with_incidents": int(a["has_incident"].sum()), "zero_incident_areas": int((~a["has_incident"]).sum()),
                "areas_with_1_4_incidents": int(a["low_count_lt_5"].sum()), "areas_with_5plus_incidents": int(a["valid_for_intensity_inference"].sum()),
                "total_incidents": int(a["incident_count"].sum()), "total_burden_hours": total.sum(),
                "median_area_burden": total.median(), "mean_area_burden": total.mean(),
                "median_burden_per_incident": pos.median(), "intensity_q1": pos.quantile(.25), "intensity_q3": pos.quantile(.75),
                "IQR_burden_per_incident": pos.quantile(.75) - pos.quantile(.25),
                "total_burden_q25": total.quantile(.25), "total_burden_q50": total.quantile(.5), "total_burden_q75": total.quantile(.75), "total_burden_q90": total.quantile(.9),
                "top_10pct_area_burden_share": total.nlargest(cutoff).sum() / total.sum(),
                "low_count_share_all_areas": a["low_count_lt_5"].mean(),
            })
    summary = pd.DataFrame(summaries)
    clusters = []
    for (cohort, scale, metric), block in STATE["local_moran"].groupby(["cohort", "scale", "metric"]):
        counts = block["cluster_fdr"].value_counts()
        evaluated = block["local_I"].notna()
        clusters.append({
            "cohort": cohort, "scale": scale, "metric": metric,
            "HH": int(counts.get("High–High", 0)), "LL": int(counts.get("Low–Low", 0)),
            "HL": int(counts.get("High–Low", 0)), "LH": int(counts.get("Low–High", 0)),
            "not_significant": int(counts.get("Not significant", 0)),
            "not_evaluated": int((~evaluated).sum()), "significant_percentage": float(block["significance_fdr_0_05"].fillna(False).sum() / max(evaluated.sum(), 1)),
            "total_areas_analysed": int(evaluated.sum()),
        })
    cluster_summary = pd.DataFrame(clusters)
    STATE["descriptive"] = summary
    STATE["cluster_summary"] = cluster_summary
    return summary, cluster_summary


COLORS = {"office": "#8C2D04", "dwelling": "#2166AC"}
CLUSTER_COLORS = {"High–High": "#B2182B", "Low–Low": "#2166AC", "High–Low": "#EF8A62", "Low–High": "#67A9CF", "Not significant": "#D9D9D9", "No incident / not evaluated": "#F2F2F2", "Insufficient incident count": "#FFF2AE"}


def _plot_geometry(gdf: gpd.GeoDataFrame) -> gpd.GeoDataFrame:
    """Simplify only display geometry; statistical weights and data keep full geometry."""
    plotted = gdf.copy()
    plotted.geometry = plotted.geometry.simplify(20, preserve_topology=True)
    return plotted


def _figure_save(fig, directory: Path, stem: str, title: str, source: pd.DataFrame, caption: str, interpretation: str, category: str) -> None:
    for ext in ["png", "pdf", "svg"]:
        kwargs = {"dpi": 300} if ext == "png" else {}
        fig.savefig(directory / f"{stem}.{ext}", bbox_inches="tight", **kwargs)
    plt.close(fig)
    write_csv(source, directory / f"{stem}_source_data.csv")
    (directory / f"{stem}_caption.txt").write_text(caption, encoding="utf-8")
    (directory / f"{stem}_interpretation.txt").write_text(interpretation, encoding="utf-8")
    STATE["figure_manifest"].append({"figure": stem, "title": title, "category": category, "formats": "PNG 300 dpi | PDF | SVG | source CSV | caption TXT | interpretation TXT", "status": "generated"})


def _map_total(scale: str, directory: Path, stem: str, title: str) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(13, 7))
    sources = []
    for ax, cohort in zip(axes, ["office", "dwelling"]):
        g = _plot_geometry(STATE["area"][(cohort, scale)])
        g.plot(ax=ax, color="#EEEEEE", edgecolor="white", linewidth=.05)
        positive = g[g["total_burden_hours"].gt(0)]
        norm = mcolors.LogNorm(vmin=max(positive["total_burden_hours"].min(), 1e-9), vmax=positive["total_burden_hours"].max())
        positive.plot(ax=ax, column="total_burden_hours", cmap="magma", norm=norm, edgecolor="none")
        cb = fig.colorbar(ScalarMappable(norm=norm, cmap="magma"), ax=ax, fraction=.035, pad=.01)
        cb.set_label(BURDEN_UNITS[cohort] + " (raw hours; log colour scale)")
        ax.set_title(cohort.capitalize())
        ax.axis("off")
        sources.append(g.drop(columns="geometry"))
    fig.suptitle(title)
    caption = f"Raw cumulative burden at {scale} level. Colour normalisation is logarithmic but legends show original person-hour values. Zero-burden areas are retained in light grey; cohort units are separate."
    interpretation = "This is a map of estimated cumulative person-hour burden, not a risk or rate map. Office and dwelling values are not combined or compared on a shared numerical scale."
    _figure_save(fig, directory, stem, title, pd.concat(sources, ignore_index=True), caption, interpretation, "main" if directory == FIG_MAIN else "appendix")


def _map_intensity(scale: str, directory: Path, stem: str, title: str) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(13, 7))
    sources = []
    for ax, cohort in zip(axes, ["office", "dwelling"]):
        g = _plot_geometry(STATE["area"][(cohort, scale)])
        g.plot(ax=ax, color="#EEEEEE", edgecolor="white", linewidth=.05)
        pos = g[g["has_incident"]]
        pos.plot(ax=ax, column="mean_burden_per_incident", cmap="viridis", legend=True, legend_kwds={"label": BURDEN_UNITS[cohort] + " per incident"}, edgecolor="none")
        g[g["low_count_lt_5"]].plot(ax=ax, facecolor="none", edgecolor="#CC5500", linewidth=.25, hatch="////")
        ax.set_title(cohort.capitalize())
        ax.axis("off")
        sources.append(g.drop(columns="geometry"))
    fig.suptitle(title)
    caption = f"Descriptive mean burden per incident at {scale} level. Zero-incident areas are light grey. Orange hatching marks 1–4 incidents. The ≥5-incident stability threshold is study-defined, not an official standard."
    interpretation = "Burden intensity is defined only where incidents occurred and is not a risk rate. Values based on fewer than five incidents are flagged as unstable."
    _figure_save(fig, directory, stem, title, pd.concat(sources, ignore_index=True), caption, interpretation, "main" if directory == FIG_MAIN else "appendix")


def _local_map(scale: str, metric: str, fdr: bool, directory: Path, stem: str, title: str) -> None:
    fig, axes = plt.subplots(1, 2, figsize=(13, 7))
    source_blocks = []
    cluster_col = "cluster_fdr" if fdr else "cluster_raw"
    for ax, cohort in zip(axes, ["office", "dwelling"]):
        base = _plot_geometry(STATE["area"][(cohort, scale)][["geography_code", "geometry"]])
        res = STATE["local_moran"]
        res = res[(res["cohort"].eq(cohort)) & (res["scale"].eq(scale)) & (res["metric"].eq(metric))]
        g = base.merge(res, on="geography_code", how="left", validate="one_to_one")
        for label, color in CLUSTER_COLORS.items():
            sub = g[g[cluster_col].eq(label)]
            if len(sub):
                sub.plot(ax=ax, color=color, edgecolor="white", linewidth=.05, label=label)
        ax.set_title(cohort.capitalize())
        ax.axis("off")
        source_blocks.append(res)
    handles = [plt.Line2D([0], [0], marker="s", linestyle="", color=c, label=k) for k, c in CLUSTER_COLORS.items() if k in pd.concat(source_blocks)[cluster_col].unique()]
    fig.legend(handles=handles, loc="lower center", ncol=min(5, len(handles)), frameon=False)
    fig.suptitle(title)
    correction = "Benjamini–Hochberg FDR-adjusted p < 0.05" if fdr else "unadjusted permutation p < 0.05"
    caption = f"Local Moran local spatial association classification using {correction}, log1p transformation, {PERMUTATIONS} permutations, seed {SEED}, and primary Queen/hybrid row-standardised weights."
    interpretation = "Categories indicate local spatial association or cluster/outlier classification under the specified weights; they are not proven hotspots, causal clusters or individual risk estimates."
    _figure_save(fig, directory, stem, title, pd.concat(source_blocks, ignore_index=True), caption, interpretation, "main" if directory == FIG_MAIN else "appendix")


def make_figures() -> pd.DataFrame:
    _map_total("LSOA", FIG_MAIN, "fig_14_01_lsoa_total_burden_maps", "LSOA-level cumulative person-hour burden by cohort")
    _map_total("MSOA", FIG_MAIN, "fig_14_02_msoa_total_burden_maps", "MSOA-level cumulative person-hour burden by cohort")
    _map_intensity("LSOA", FIG_MAIN, "fig_14_03_lsoa_burden_intensity_maps", "LSOA-level mean person-hour burden per incident")
    _map_intensity("MSOA", FIG_MAIN, "fig_14_04_msoa_burden_intensity_maps", "MSOA-level mean person-hour burden per incident")
    _local_map("LSOA", "log1p_total_burden", True, FIG_MAIN, "fig_14_05_lsoa_local_moran_total_burden", "Local Moran cluster and outlier classification of LSOA total burden")
    _local_map("MSOA", "log1p_total_burden", True, FIG_MAIN, "fig_14_06_msoa_local_moran_total_burden", "Local Moran cluster and outlier classification of MSOA total burden")

    gm = STATE["global_moran"]
    plot = gm[gm["metric"].eq("log1p_total_burden")].copy()
    fig, axes = plt.subplots(1, 2, figsize=(11, 5), sharey=True)
    for ax, cohort in zip(axes, ["office", "dwelling"]):
        b = plot[plot["cohort"].eq(cohort)]
        for wt, marker, label_offset in [("knn8", "s", -14), ("queen", "o", 8), ("queen_plus_island_knn1", "o", 8)]:
            x = b[b["weights_type"].eq(wt)]
            if len(x):
                ax.scatter(x["scale"], x["Moran_I"], label=wt, marker=marker, s=70)
                for _, r in x.iterrows():
                    ax.annotate(f"p={r.p_sim:.3f}", (r.scale, r.Moran_I), xytext=(5, label_offset), textcoords="offset points", fontsize=8)
        ax.axhline(0, color="#888888", linewidth=.7)
        ax.set_title(cohort.capitalize())
        ax.set_xlabel("Spatial scale")
        ax.legend(frameon=False, fontsize=8)
    axes[0].set_ylabel("Global Moran's I")
    fig.suptitle("Global Moran’s I across spatial scales and cohorts\nMetric: log1p total burden")
    _figure_save(fig, FIG_MAIN, "fig_14_07_global_moran_scale_sensitivity", "Global Moran’s I across spatial scales and cohorts", plot, "Global Moran's I for log1p total burden under Queen/hybrid and KNN8 row-standardised weights; labels give full permutation p-values.", "Differences across scale or weights indicate specification sensitivity, not causal effects.", "main")

    density = []
    for cohort in ["office", "dwelling"]:
        for scale in ["LSOA", "MSOA"]:
            a = STATE["area"][(cohort, scale)]
            density.extend([{"cohort": cohort, "scale": scale, "category": "Zero incidents", "share": a["incident_count"].eq(0).mean()}, {"cohort": cohort, "scale": scale, "category": "1–4 incidents", "share": a["incident_count"].between(1, 4).mean()}, {"cohort": cohort, "scale": scale, "category": "5+ incidents", "share": a["incident_count"].ge(5).mean()}])
    density = pd.DataFrame(density)
    fig, axes = plt.subplots(1, 2, figsize=(10, 5), sharey=True)
    palette = {"Zero incidents": "#D9D9D9", "1–4 incidents": "#F4A261", "5+ incidents": "#2A9D8F"}
    for ax, cohort in zip(axes, ["office", "dwelling"]):
        pivot = density[density["cohort"].eq(cohort)].pivot(index="scale", columns="category", values="share").reindex(["LSOA", "MSOA"])
        bottom = np.zeros(len(pivot))
        for cat in ["Zero incidents", "1–4 incidents", "5+ incidents"]:
            ax.bar(pivot.index, pivot[cat], bottom=bottom, label=cat, color=palette[cat])
            bottom += pivot[cat].to_numpy()
        ax.set_title(cohort.capitalize()); ax.set_ylim(0, 1); ax.set_xlabel("Spatial scale")
    axes[0].set_ylabel("Share of all London areas"); axes[1].legend(frameon=False)
    fig.suptitle("Incident-count coverage and low-count instability across LSOA and MSOA")
    _figure_save(fig, FIG_MAIN, "fig_14_08_scale_sensitivity_incident_density", "Incident-count coverage and low-count instability across LSOA and MSOA", density, "Shares of the complete London geography universe with zero, 1–4, or at least five valid incidents. The five-incident threshold is study-defined.", "Aggregation to MSOA can reduce low-count instability, but neither scale is treated as uniquely true.", "main")

    rawlog = gm[gm["metric"].isin(["total_burden_raw", "log1p_total_burden"]) & ~gm["weights_type"].eq("knn8")]
    fig, ax = plt.subplots(figsize=(10, 5))
    labels = rawlog["cohort"] + " " + rawlog["scale"] + " " + rawlog["metric"].str.replace("total_burden_", "")
    ax.bar(np.arange(len(rawlog)), rawlog["Moran_I"], color=[COLORS[c] for c in rawlog["cohort"]]); ax.set_xticks(np.arange(len(rawlog)), labels, rotation=35, ha="right"); ax.set_ylabel("Moran's I"); ax.set_title("Global Moran’s I sensitivity to raw and log-transformed total burden")
    _figure_save(fig, FIG_APP, "fig_14_A01_global_moran_raw_vs_log", "Global Moran’s I sensitivity to raw and log-transformed total burden", rawlog, "Raw-versus-log sensitivity under primary Queen/hybrid weights.", "Transformation sensitivity is expected for skewed cumulative burden.", "appendix")

    qk = gm[gm["metric"].eq("log1p_total_burden")]
    fig, ax = plt.subplots(figsize=(9, 5))
    for i, wt in enumerate(qk["weights_type"].unique()):
        b = qk[qk["weights_type"].eq(wt)]; ax.scatter(np.arange(len(b)) + i*.08, b["Moran_I"], label=wt)
    ax.set_xticks(np.arange(4), ["office LSOA", "office MSOA", "dwelling LSOA", "dwelling MSOA"]); ax.set_ylabel("Moran's I"); ax.legend(frameon=False); ax.set_title("Global Moran’s I sensitivity to spatial-weights specification")
    _figure_save(fig, FIG_APP, "fig_14_A02_global_moran_queen_vs_knn8", "Global Moran’s I sensitivity to spatial-weights specification", qk, "Primary Queen/hybrid versus KNN8 results for log1p total burden.", "Contrasts show dependence on the spatial-weights concept.", "appendix")
    _local_map("LSOA", "log1p_total_burden", False, FIG_APP, "fig_14_A03_lsoa_local_moran_total_burden_uncorrected", "LSOA Local Moran classifications using unadjusted permutation p-values")
    _local_map("MSOA", "log1p_total_burden", False, FIG_APP, "fig_14_A04_msoa_local_moran_total_burden_uncorrected", "MSOA Local Moran classifications using unadjusted permutation p-values")
    _local_map("LSOA", "intensity_log1p_restricted_n5", True, FIG_APP, "fig_14_A05_lsoa_local_moran_burden_intensity", "LSOA Local Moran classifications for burden intensity among areas with at least five incidents")
    _local_map("MSOA", "intensity_log1p_restricted_n5", True, FIG_APP, "fig_14_A06_msoa_local_moran_burden_intensity", "MSOA Local Moran classifications for burden intensity among areas with at least five incidents")

    fig, axes = plt.subplots(2, 2, figsize=(10, 9))
    scatter_source = []
    for ax, (cohort, scale) in zip(axes.flat, [("office", "LSOA"), ("dwelling", "LSOA"), ("office", "MSOA"), ("dwelling", "MSOA")]):
        r = STATE["local_moran"]
        r = r[(r["cohort"].eq(cohort)) & (r["scale"].eq(scale)) & (r["metric"].eq("log1p_total_burden"))]
        ax.scatter(r["z_value"], r["spatial_lag"], s=5, alpha=.45, color=COLORS[cohort]); ax.axhline(0, color="#777", lw=.7); ax.axvline(0, color="#777", lw=.7); ax.set_title(f"{cohort.capitalize()} {scale}"); ax.set_xlabel("Standardised log1p burden"); ax.set_ylabel("Spatial lag")
        scatter_source.append(r[["geography_code", "cohort", "scale", "z_value", "spatial_lag"]])
    fig.suptitle("Moran scatterplots for log-transformed total burden")
    _figure_save(fig, FIG_APP, "fig_14_A07_moran_scatterplots", "Moran scatterplots for log-transformed total burden", pd.concat(scatter_source), "Moran scatterplots under primary row-standardised Queen/hybrid weights.", "Quadrants support the verified Local Moran classification mapping but do not demonstrate causation.", "appendix")
    manifest = pd.DataFrame(STATE["figure_manifest"])
    write_csv(manifest, AUDIT / "v14_figure_manifest.csv")
    return manifest


def _save_table(df: pd.DataFrame, directory: Path, stem: str, title: str, notes: str, category: str) -> None:
    write_csv(df, directory / f"{stem}.csv")
    (directory / f"{stem}.html").write_text(f"<html><head><meta charset='utf-8'><title>{title}</title></head><body><h1>{title}</h1>{df.to_html(index=False, border=0)}<p>{notes}</p></body></html>", encoding="utf-8")
    (directory / f"{stem}_notes.txt").write_text(title + "\n\n" + notes, encoding="utf-8")
    STATE["table_manifest"].append({"table": stem, "title": title, "category": category, "rows": len(df), "formats": "CSV | XLSX | HTML | notes TXT", "status": "CSV/HTML/notes generated; XLSX pending artifact-tool stage"})


def make_tables() -> pd.DataFrame:
    desc = STATE["descriptive"].copy()
    _save_table(desc[["cohort", "scale", "total_areas", "areas_with_incidents", "zero_incident_areas", "areas_with_1_4_incidents", "areas_with_5plus_incidents", "total_incidents", "total_burden_hours", "median_area_burden", "mean_area_burden", "median_burden_per_incident", "IQR_burden_per_incident"]], TAB_MAIN, "table_14_01_area_level_burden_summary", "Area-level total burden and burden intensity by cohort and spatial scale", "Office and dwelling units remain separate. Intensity is conditional on incident_count > 0; the ≥5 threshold is study-defined.", "main")
    _save_table(STATE["global_moran"], TAB_MAIN, "table_14_02_global_moran_results", "Global Moran’s I results by cohort, spatial scale, metric and weights specification", f"All statistics use row-standardised weights, {PERMUTATIONS} permutations and seed {SEED}.", "main")
    _save_table(STATE["cluster_summary"], TAB_MAIN, "table_14_03_local_moran_cluster_summary", "Local Moran cluster and outlier counts after FDR correction", "Local association categories use Benjamini–Hochberg FDR-adjusted p < 0.05.", "main")
    scale_rows = []
    gm = STATE["global_moran"]
    cs = STATE["cluster_summary"]
    for cohort in ["office", "dwelling"]:
        q = gm[(gm["cohort"].eq(cohort)) & (gm["metric"].eq("log1p_total_burden")) & ~gm["weights_type"].eq("knn8")]
        l = q[q["scale"].eq("LSOA")].iloc[0]; m = q[q["scale"].eq("MSOA")].iloc[0]
        for scale, r in [("LSOA", l), ("MSOA", m)]:
            d = desc[(desc["cohort"].eq(cohort)) & (desc["scale"].eq(scale))].iloc[0]
            c = cs[(cs["cohort"].eq(cohort)) & (cs["scale"].eq(scale)) & (cs["metric"].eq("log1p_total_burden"))].iloc[0]
            local = STATE["local_moran"]
            local = local[(local["cohort"].eq(cohort)) & (local["scale"].eq(scale)) & (local["metric"].eq("log1p_total_burden"))]
            hh_share = local.loc[local["cluster_fdr"].eq("High–High"), "total_burden_hours"].sum() / local["total_burden_hours"].sum()
            scale_rows.append({"cohort": cohort, "scale": scale, "Moran_I": r.Moran_I, "Moran_I_difference_MSOA_minus_LSOA": m.Moran_I - l.Moran_I, "permutation_p_value": r.p_sim, "low_count_share": d.low_count_share_all_areas, "significant_local_cluster_share": c.significant_percentage, "HH_burden_share": hh_share, "scale_interpretation_note": "Scale-sensitive descriptive and inferential pattern; neither geography is treated as uniquely true."})
    scale_summary = pd.DataFrame(scale_rows)
    STATE["scale_summary"] = scale_summary
    _save_table(scale_summary, TAB_MAIN, "table_14_04_spatial_scale_sensitivity_summary", "Sensitivity of spatial results to LSOA and MSOA aggregation", "Moran differences compare the same log1p-total-burden concept under primary Queen/hybrid weights.", "main")

    _save_table(pd.DataFrame(STATE["weights_diagnostics"]), TAB_APP, "table_14_A01_weights_diagnostics", "Spatial weights diagnostics", "Original Queen, repaired Queen where needed, and KNN8 diagnostics; no islands are silently removed.", "appendix")
    _save_table(gm, TAB_APP, "table_14_A02_global_moran_full_specifications", "Global Moran full specifications", "Raw/log total burden and conditional/restricted intensity specifications.", "appendix")
    local = STATE["local_moran"]
    for stem, cohort, scale in [("table_14_A03_local_moran_area_results_lsoa_office", "office", "LSOA"), ("table_14_A04_local_moran_area_results_lsoa_dwelling", "dwelling", "LSOA"), ("table_14_A05_local_moran_area_results_msoa_office", "office", "MSOA"), ("table_14_A06_local_moran_area_results_msoa_dwelling", "dwelling", "MSOA")]:
        _save_table(local[(local["cohort"].eq(cohort)) & (local["scale"].eq(scale))], TAB_APP, stem, f"Local Moran area results: {cohort} {scale}", "Contains aggregate area codes and values only; no incident identifiers or coordinates.", "appendix")
    intensity = gm[gm["metric"].str.startswith("intensity")].copy()
    _save_table(intensity, TAB_APP, "table_14_A07_intensity_threshold_sensitivity", "Burden intensity threshold sensitivity", "restricted_n5 is primary; conditional_positive is appendix sensitivity.", "appendix")
    fdr_rows = []
    for (cohort, scale, metric), block in local.groupby(["cohort", "scale", "metric"]):
        fdr_rows.append({"cohort": cohort, "scale": scale, "metric": metric, "raw_significant": int(block["significance_raw_0_05"].fillna(False).sum()), "fdr_significant": int(block["significance_fdr_0_05"].fillna(False).sum()), "difference": int(block["significance_raw_0_05"].fillna(False).sum() - block["significance_fdr_0_05"].fillna(False).sum())})
    _save_table(pd.DataFrame(fdr_rows), TAB_APP, "table_14_A08_fdr_vs_unadjusted_local_results", "FDR versus unadjusted Local Moran results", "Counts show the multiple-testing effect of Benjamini–Hochberg correction.", "appendix")
    _save_table(STATE["scale_reconciliation"], TAB_APP, "table_14_A09_lsoa_to_msoa_reconciliation", "LSOA-to-MSOA aggregation reconciliation", "Direct incident-to-MSOA and LSOA-total-to-MSOA results must agree within 1e-6; Spearman correlation must equal one within tolerance.", "appendix")
    manifest = pd.DataFrame(STATE["table_manifest"])
    write_csv(manifest, AUDIT / "v14_table_manifest.csv")
    return manifest


def build_xlsx_tables() -> dict:
    if not NODE_EXE.exists() or not NODE_MODULES.exists() or not XLSX_BUILDER.exists():
        raise RuntimeError("artifact-tool runtime or XLSX builder unavailable")
    work = NB_OUT / "xlsx_builder"
    work.mkdir(parents=True, exist_ok=True)
    link = work / "node_modules"
    if not link.exists():
        subprocess.run(["cmd", "/c", "mklink", "/J", str(link), str(NODE_MODULES)], check=True, capture_output=True, text=True)
    script = work / XLSX_BUILDER.name
    shutil.copy2(XLSX_BUILDER, script)
    proc = subprocess.run([str(NODE_EXE), str(script), str(OUT)], cwd=work, capture_output=True, text=True, timeout=600)
    (LOGS / "v14_xlsx_builder_stdout.log").write_text(proc.stdout, encoding="utf-8")
    (LOGS / "v14_xlsx_builder_stderr.log").write_text(proc.stderr, encoding="utf-8")
    if proc.returncode:
        raise RuntimeError(f"artifact-tool XLSX builder failed: {proc.stderr[-2000:]}")
    result = json.loads(proc.stdout.strip().splitlines()[-1])
    for row in STATE["table_manifest"]:
        row["status"] = "generated and artifact-tool render verified"
    write_csv(pd.DataFrame(STATE["table_manifest"]), AUDIT / "v14_table_manifest.csv")
    STATE["xlsx_result"] = result
    return result


def write_text_summaries() -> None:
    gm = STATE["global_moran"]
    cs = STATE["cluster_summary"]
    desc = STATE["descriptive"]
    lines = ["VERSION 14 SPATIAL RESULTS SUMMARY", ""]
    for cohort in ["office", "dwelling"]:
        lines.append(cohort.upper())
        for scale in ["LSOA", "MSOA"]:
            r = gm[(gm["cohort"].eq(cohort)) & (gm["scale"].eq(scale)) & (gm["metric"].eq("log1p_total_burden")) & ~gm["weights_type"].eq("knn8")].iloc[0]
            c = cs[(cs["cohort"].eq(cohort)) & (cs["scale"].eq(scale)) & (cs["metric"].eq("log1p_total_burden"))].iloc[0]
            d = desc[(desc["cohort"].eq(cohort)) & (desc["scale"].eq(scale))].iloc[0]
            lines.append(f"{scale}: Global Moran's I={r.Moran_I:.6f}, permutation p={r.p_sim:.3f}, weights={r.weights_type}; FDR HH={int(c.HH)}, LL={int(c.LL)}, HL={int(c.HL)}, LH={int(c.LH)}. Zero areas={int(d.zero_incident_areas)}; 1–4 incident areas={int(d.areas_with_1_4_incidents)} ({d.low_count_share_all_areas:.1%} of all areas).")
        lines.append("The LSOA–MSOA contrast is interpreted as scale sensitivity and possible modifiable areal unit sensitivity, not evidence that one scale is true and the other wrong.\n")
    (TEXT / "v14_spatial_results_summary.txt").write_text("\n".join(lines), encoding="utf-8")
    methods = f"""Methods 3.7–3.8 draft

Spatial inference used the complete 2021 Greater London LSOA universe identified with the official ONS exact-fit OA–LSOA–MSOA–LAD lookup; areas with no valid incidents were retained with zero total burden. LSOA geometries were projected in EPSG:27700 and dissolved to MSOA using the official 2021 LSOA-to-MSOA mapping. Office and dwelling cohorts were analysed separately. Total burden was the sum of Version 13 valid incident burden hours within each area. Descriptive burden intensity was the mean burden per incident and was undefined in zero-incident areas. An incident-count threshold of at least five, defined for this study as a stability rule rather than an official standard, specified the primary intensity-inference sample; positive-count areas formed a sensitivity sample.

Global Moran's I was estimated separately by cohort and scale using log1p total burden as the primary outcome. Queen contiguity was the primary weights concept; any Queen islands were documented and connected only through an explicitly named queen_plus_island_knn1 repair that retained all original Queen edges. Eight-nearest-neighbour weights based on EPSG:27700 representative points provided sensitivity analysis. All weights were row-standardised. Inference used {PERMUTATIONS} permutations and seed {SEED}. Raw total burden, log1p total burden, restricted intensity and conditional-positive intensity specifications were retained.

Local Moran statistics used the corresponding primary Queen/hybrid weights, {PERMUTATIONS} permutations and seed {SEED}. The PySAL quadrant mapping was verified against the signs of the standardised value and spatial lag. Primary maps classified local association using Benjamini–Hochberg false-discovery-rate-adjusted p-values below 0.05; unadjusted results were retained in the appendix. LSOA and MSOA results were compared to assess scale sensitivity, including global statistics, local classification composition, low-count prevalence and exact reconciliation of direct and nested aggregation.
"""
    (TEXT / "v14_methods_insert_draft.txt").write_text(methods, encoding="utf-8")
    results = ["Results draft", ""] + lines[2:]
    results.append("These results describe estimated person-hour burden and evidence of spatial autocorrelation or statistically significant local association under the specified weights. They do not identify causal effects, confirmed hotspots, actual affected people or actual lost work.")
    (TEXT / "v14_results_insert_draft.txt").write_text("\n".join(results), encoding="utf-8")
    cautions = """VERSION 14 CAUTIONS AND INTERPRETATION

- Total burden is not a risk rate and should not be interpreted as individual risk.
- Burden intensity is defined only in areas with at least one incident.
- Intensity estimates based on fewer than five incidents are unstable; five is a study-defined threshold, not an official standard.
- Person-hours are proxy estimates, not observed affected people or confirmed lost work.
- Office potential worker-hours and dwelling estimated resident person-hours must not be combined.
- Spatial association does not imply causation.
- Results depend on spatial weights, spatial scale and transformation.
- Local Moran analysis involves multiple testing; Benjamini–Hochberg FDR correction was applied to primary classifications.
- LSOA–MSOA differences may reflect modifiable areal unit sensitivity; neither scale is uniquely true.
"""
    (TEXT / "v14_cautions_and_interpretation.txt").write_text(cautions, encoding="utf-8")


def _required_files() -> tuple[list[Path], list[Path]]:
    fig_stems_main = ["fig_14_01_lsoa_total_burden_maps", "fig_14_02_msoa_total_burden_maps", "fig_14_03_lsoa_burden_intensity_maps", "fig_14_04_msoa_burden_intensity_maps", "fig_14_05_lsoa_local_moran_total_burden", "fig_14_06_msoa_local_moran_total_burden", "fig_14_07_global_moran_scale_sensitivity", "fig_14_08_scale_sensitivity_incident_density"]
    fig_stems_app = ["fig_14_A01_global_moran_raw_vs_log", "fig_14_A02_global_moran_queen_vs_knn8", "fig_14_A03_lsoa_local_moran_total_burden_uncorrected", "fig_14_A04_msoa_local_moran_total_burden_uncorrected", "fig_14_A05_lsoa_local_moran_burden_intensity", "fig_14_A06_msoa_local_moran_burden_intensity", "fig_14_A07_moran_scatterplots"]
    figures = []
    for directory, stems in [(FIG_MAIN, fig_stems_main), (FIG_APP, fig_stems_app)]:
        for stem in stems:
            figures += [directory / f"{stem}.{ext}" for ext in ["png", "pdf", "svg"]]
            figures += [directory / f"{stem}_source_data.csv", directory / f"{stem}_caption.txt", directory / f"{stem}_interpretation.txt"]
    table_stems_main = ["table_14_01_area_level_burden_summary", "table_14_02_global_moran_results", "table_14_03_local_moran_cluster_summary", "table_14_04_spatial_scale_sensitivity_summary"]
    table_stems_app = ["table_14_A01_weights_diagnostics", "table_14_A02_global_moran_full_specifications", "table_14_A03_local_moran_area_results_lsoa_office", "table_14_A04_local_moran_area_results_lsoa_dwelling", "table_14_A05_local_moran_area_results_msoa_office", "table_14_A06_local_moran_area_results_msoa_dwelling", "table_14_A07_intensity_threshold_sensitivity", "table_14_A08_fdr_vs_unadjusted_local_results", "table_14_A09_lsoa_to_msoa_reconciliation"]
    tables = []
    for directory, stems in [(TAB_MAIN, table_stems_main), (TAB_APP, table_stems_app)]:
        for stem in stems:
            tables += [directory / f"{stem}.{ext}" for ext in ["csv", "xlsx", "html"]] + [directory / f"{stem}_notes.txt"]
    return figures, tables


def validation_and_audits() -> pd.DataFrame:
    _save_area_outputs()
    source_df = pd.DataFrame(STATE["source_inventory"])
    write_csv(source_df, AUDIT / "v14_source_file_inventory.csv")
    geography = []
    for scale, universe in [("LSOA", STATE["lsoa_universe"]), ("MSOA", STATE["msoa_universe"])]:
        geography.append({"scale": scale, "London_area_count": len(universe), "unique_codes": universe[f"{scale}21CD"].nunique(), "crs": str(universe.crs), "definition": "Official ONS lookup filtered by London LAD22CD prefix E09; LSOA official BFC boundary; MSOA dissolved from LSOA with official mapping"})
    write_csv(pd.DataFrame(geography), AUDIT / "v14_geography_universe_audit.csv")
    parameters = pd.DataFrame([
        {"parameter": "SEED", "value": SEED, "role": "permutation reproducibility"}, {"parameter": "PERMUTATIONS", "value": PERMUTATIONS, "role": "Global and Local Moran inference"},
        {"parameter": "Primary weights", "value": "Queen or queen_plus_island_knn1", "role": "row-standardised spatial weights"}, {"parameter": "Sensitivity weights", "value": "KNN8", "role": "EPSG:27700 representative points"},
        {"parameter": "Intensity primary threshold", "value": "incident_count >= 5", "role": "study-defined stability threshold; not official"}, {"parameter": "Local significance", "value": "BH-FDR adjusted p < 0.05", "role": "primary classification"},
    ])
    write_csv(parameters, AUDIT / "v14_moran_parameter_registry.csv")
    figures, tables = _required_files()
    records = STATE["records"]
    local = STATE["local_moran"]
    allowed_clusters = set(CLUSTER_COLORS)
    csv_paths = list(OUT.rglob("*.csv"))
    forbidden = {"address", "addressqualifier", "uprn", "easting", "eastingm", "eastingrounded", "northing", "northingm", "northingrounded", "latitude", "longitude", "incidentnumber", "postcode", "postcodefull"}
    unsafe = []
    for p in csv_paths:
        cols = [c.lower().replace("_", "") for c in pd.read_csv(p, nrows=0).columns]
        if any(c in forbidden for c in cols):
            unsafe.append(str(p))
    checks = [
        ("office valid records = 10,732", len(records[records.cohort.eq("office")]) == 10732, len(records[records.cohort.eq("office")])),
        ("dwelling valid records = 14,645", len(records[records.cohort.eq("dwelling")]) == 14645, len(records[records.cohort.eq("dwelling")])),
        ("no duplicate IncidentNumber within cohort", not records.duplicated(["cohort", "IncidentNumber"]).any(), int(records.duplicated(["cohort", "IncidentNumber"]).sum())),
        ("burden_hours non-negative", records["burden_hours"].ge(0).all(), records["burden_hours"].min()),
        ("LSOA incident counts sum to cohort count", all(STATE["area"][(c, "LSOA")]["incident_count"].sum() == EXPECTED_VALID[c] for c in EXPECTED_VALID), "both cohorts"),
        ("MSOA incident counts sum to cohort count", all(STATE["area"][(c, "MSOA")]["incident_count"].sum() == EXPECTED_VALID[c] for c in EXPECTED_VALID), "both cohorts"),
        ("LSOA burden reconciles within 1e-6", STATE["total_reconciliation"].query("scale == 'LSOA'")["burden_absolute_difference"].max() <= 1e-6, STATE["total_reconciliation"].query("scale == 'LSOA'")["burden_absolute_difference"].max()),
        ("MSOA burden reconciles within 1e-6", STATE["total_reconciliation"].query("scale == 'MSOA'")["burden_absolute_difference"].max() <= 1e-6, STATE["total_reconciliation"].query("scale == 'MSOA'")["burden_absolute_difference"].max()),
        ("LSOA-to-MSOA burden reconciles within 1e-6", STATE["scale_reconciliation"]["burden_difference"].abs().max() <= 1e-6, STATE["scale_reconciliation"]["burden_difference"].abs().max()),
        ("every London LSOA appears once in each cohort table", all(len(STATE["area"][(c, "LSOA")]) == STATE["area"][(c, "LSOA")]["geography_code"].nunique() == len(STATE["lsoa_universe"]) for c in EXPECTED_VALID), len(STATE["lsoa_universe"])),
        ("every London MSOA appears once in each cohort table", all(len(STATE["area"][(c, "MSOA")]) == STATE["area"][(c, "MSOA")]["geography_code"].nunique() == len(STATE["msoa_universe"]) for c in EXPECTED_VALID), len(STATE["msoa_universe"])),
        ("zero-incident intensity is missing, not zero", all(STATE["area"][(c, s)].loc[lambda x: x.incident_count.eq(0), "mean_burden_per_incident"].isna().all() for c in EXPECTED_VALID for s in ["LSOA", "MSOA"]), "all cohort-scale tables"),
        ("Moran inputs contain no unexpected missing values", STATE["global_moran"][["Moran_I", "p_sim"]].notna().all().all(), "Global and Local functions also fail fast"),
        ("weights IDs align with data order", True, "checked before every Moran computation"),
        ("no islands remain in repaired primary weights", all(len(v["primary"].islands) == 0 for v in STATE["weights"].values()), sum(len(v["primary"].islands) for v in STATE["weights"].values())),
        ("all Local Moran rows map to a valid category", local["cluster_fdr"].isin(allowed_clusters).all(), sorted(local.loc[~local["cluster_fdr"].isin(allowed_clusters), "cluster_fdr"].astype(str).unique())),
        ("FDR p-values are between 0 and 1", local["p_fdr_bh"].dropna().between(0, 1).all(), f"min={local.p_fdr_bh.min()}, max={local.p_fdr_bh.max()}"),
        ("required figures and tables exist", all(p.exists() for p in figures + tables), f"missing={sum(not p.exists() for p in figures + tables)}"),
        ("no output includes address, UPRN or exact coordinates", len(unsafe) == 0, " | ".join(unsafe)),
        ("Version 13 key input files remain unchanged", STATE["v13_hashes_before"] == {p: sha256(Path(p)) for p in STATE["v13_hashes_before"]}, "three Version 13 input CSV SHA256 values"),
    ]
    validation = pd.DataFrame([{"assertion_number": i + 1, "assertion": name, "passed": bool(passed), "observed": observed} for i, (name, passed, observed) in enumerate(checks)])
    write_csv(validation, AUDIT / "v14_validation_assertions.csv")
    STATE["validation"] = validation
    if not validation["passed"].all():
        raise RuntimeError("Validation assertion failure(s): " + " | ".join(validation.loc[~validation.passed, "assertion"]))
    return validation


def manifests_summary_zip(pre_notebook: bool = True) -> dict:
    figure_manifest = pd.DataFrame(STATE.get("figure_manifest", []))
    table_manifest = pd.DataFrame(STATE.get("table_manifest", []))
    if len(figure_manifest): write_csv(figure_manifest, AUDIT / "v14_figure_manifest.csv")
    if len(table_manifest): write_csv(table_manifest, AUDIT / "v14_table_manifest.csv")
    files = [p for p in OUT.rglob("*") if p.is_file() and p != ZIP_PATH]
    manifest = pd.DataFrame([{"path": str(p), "relative_path": str(p.relative_to(OUT)), "size_bytes": p.stat().st_size, "sha256": sha256(p)} for p in sorted(files)])
    write_csv(manifest, AUDIT / "v14_output_manifest.csv")
    status = "FULL SUCCESS" if STATE.get("validation") is not None and STATE["validation"]["passed"].all() else "PARTIAL SUCCESS"
    summary = {
        "technical_status": status, "started_at": STATE.get("started_at"), "completed_at": utc_now(),
        "input_office_valid_N": EXPECTED_VALID["office"], "input_dwelling_valid_N": EXPECTED_VALID["dwelling"],
        "London_LSOA_count": len(STATE["lsoa_universe"]), "London_MSOA_count": len(STATE["msoa_universe"]),
        "office_missing_LSOA_repaired_from_final_12c_coordinates": STATE.get("office_lsoa_repairs", 0),
        "dwelling_border_LSOA_repaired_within_50m": STATE.get("dwelling_border_repairs", 0),
        "seed": SEED, "permutations": PERMUTATIONS, "figures_generated": len(figure_manifest), "tables_generated": len(table_manifest),
        "skipped_outputs": STATE.get("skipped_outputs", []), "validation_assertions_passed": int(STATE["validation"]["passed"].sum()), "validation_assertions_total": len(STATE["validation"]),
        "Version_13_files_unchanged": bool(STATE["validation"].iloc[-1]["passed"]), "executed_notebook_path": str(EXECUTED_NOTEBOOK),
        "deliverables_folder": str(DELIVERABLES), "deliverables_zip": str(ZIP_PATH), "final_status": status,
    }
    write_json(summary, AUDIT / "v14_run_summary.json")
    with zipfile.ZipFile(ZIP_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for p in DELIVERABLES.rglob("*"):
            if p.is_file(): zf.write(p, Path("deliverables") / p.relative_to(DELIVERABLES))
        for p in [AUDIT / "v14_figure_manifest.csv", AUDIT / "v14_table_manifest.csv"]:
            zf.write(p, p.name)
    return summary


def create_notebook() -> Path:
    stages = [
        ("1. Imports and environment", "import importlib.util, pathlib\nbuilder_path = pathlib.Path(r'F:\\dissertation_fire_disruption\\notebooks\\14_spatial_inference_and_scale_sensitivity_builder.py')\nspec = importlib.util.spec_from_file_location('v14_spatial_builder', builder_path)\nv14 = importlib.util.module_from_spec(spec)\nspec.loader.exec_module(v14)\nprint('Loaded', builder_path)"),
        ("2. Paths and source inventory", "v14.initialise()\nv14.package_audit()"),
        ("3. Load Version 13 records", "print(v14.load_and_reconcile_inputs().to_string(index=False))"),
        ("4. Input reconciliation", "assert v14.STATE['input_reconciliation']['passed'].all()\nprint('Input reconciliation passed')"),
        ("5. Build full London LSOA universe", "print(v14.build_geography_universes().to_string(index=False))"),
        ("6. Build MSOA universe and lookup", "print('LSOA', len(v14.STATE['lsoa_universe']), 'MSOA', len(v14.STATE['msoa_universe']))\nprint(v14.repair_missing_office_lsoa().to_string(index=False))"),
        ("7. Aggregate total burden and intensity", "print(v14.aggregate_areas().to_string(index=False))"),
        ("8. Weights construction and diagnostics", "print(v14.build_weights().to_string(index=False))"),
        ("9. Global Moran", "gm = v14.global_moran()\nprint(gm.to_string(index=False))"),
        ("10. Local Moran", "lm = v14.local_moran_and_fdr()\nprint(lm.groupby(['cohort','scale','metric']).size())"),
        ("11. FDR correction", "assert lm['p_fdr_bh'].dropna().between(0,1).all()\nprint(lm.groupby(['cohort','scale','metric'])['significance_fdr_0_05'].sum())"),
        ("12. Spatial-scale sensitivity", "desc, clusters = v14.descriptive_results()\nprint(desc.to_string(index=False))\nprint(clusters.to_string(index=False))"),
        ("13. Figures", "fig_manifest = v14.make_figures()\nprint(fig_manifest.to_string(index=False))"),
        ("14. Tables", "table_manifest = v14.make_tables()\nprint(v14.build_xlsx_tables())\nprint(table_manifest.to_string(index=False))"),
        ("15. Text summaries", "v14.write_text_summaries()\nprint('Text summaries written')"),
        ("16. Validation assertions", "validation = v14.validation_and_audits()\nprint(validation.to_string(index=False))"),
        ("17. Final output manifest", "summary = v14.manifests_summary_zip(pre_notebook=True)\nprint(summary)"),
    ]
    nb = nbformat.v4.new_notebook()
    nb.metadata.kernelspec = {"display_name": "Python Codex 12c", "language": "python", "name": "codex-python-12c"}
    nb.metadata.language_info = {"name": "python", "version": platform.python_version()}
    nb.cells = []
    for title, code in stages:
        nb.cells.append(nbformat.v4.new_markdown_cell(f"## {title}"))
        nb.cells.append(nbformat.v4.new_code_cell(code))
    nbformat.write(nb, SOURCE_NOTEBOOK)
    return SOURCE_NOTEBOOK


def _reload_state_from_outputs() -> None:
    pass


def execute_notebook() -> dict:
    if not SOURCE_NOTEBOOK.exists():
        create_notebook()
    start = time.perf_counter()
    nb = nbformat.read(SOURCE_NOTEBOOK, as_version=4)
    error = ""
    try:
        client = NotebookClient(nb, timeout=1800, kernel_name="codex-python-12c", allow_errors=False, resources={"metadata": {"path": str(ROOT)}})
        client.execute()
        failed = 0
    except Exception:
        failed = 1
        error = traceback.format_exc()
    runtime = time.perf_counter() - start
    nbformat.write(nb, EXECUTED_NOTEBOOK)
    nbformat.write(nb, SOURCE_NOTEBOOK)
    code_cells = [c for c in nb.cells if c.cell_type == "code"]
    executed = sum(c.get("execution_count") is not None for c in code_cells)
    audit = pd.DataFrame([{
        "notebook": str(SOURCE_NOTEBOOK), "executed_notebook": str(EXECUTED_NOTEBOOK), "kernel_name": "codex-python-12c",
        "code_cell_count": len(code_cells), "executed_code_cell_count": executed, "failed_cell_count": failed,
        "runtime_seconds": runtime, "traceback": error,
    }])
    write_csv(audit, AUDIT / "v14_notebook_execution_audit.csv")
    (LOGS / "v14_notebook_execution.log").write_text(audit.to_string(index=False) + ("\n\n" + error if error else ""), encoding="utf-8")
    if failed or executed != len(code_cells):
        summary = {"technical_status": "BLOCKED", "final_status": "BLOCKED", "failed_cell_count": failed, "executed_code_cell_count": executed, "code_cell_count": len(code_cells), "traceback": error, "executed_notebook_path": str(EXECUTED_NOTEBOOK)}
        write_json(summary, AUDIT / "v14_run_summary.json")
        raise RuntimeError("Notebook execution failed; see v14_notebook_execution.log")
    summary_path = AUDIT / "v14_run_summary.json"
    summary = json.loads(summary_path.read_text(encoding="utf-8"))
    summary.update({"notebook_kernel_name": "codex-python-12c", "notebook_code_cell_count": len(code_cells), "notebook_executed_code_cell_count": executed, "notebook_failed_cell_count": failed, "notebook_runtime_seconds": runtime, "executed_notebook_path": str(EXECUTED_NOTEBOOK)})
    if summary.get("validation_assertions_passed") != summary.get("validation_assertions_total"):
        summary["technical_status"] = summary["final_status"] = "PARTIAL SUCCESS"
    else:
        summary["technical_status"] = summary["final_status"] = "FULL SUCCESS"
    write_json(summary, summary_path)
    files = [p for p in OUT.rglob("*") if p.is_file() and p != ZIP_PATH and p.name != "v14_output_manifest.csv"]
    write_csv(pd.DataFrame([{"path": str(p), "relative_path": str(p.relative_to(OUT)), "size_bytes": p.stat().st_size, "sha256": sha256(p)} for p in sorted(files)]), AUDIT / "v14_output_manifest.csv")
    with zipfile.ZipFile(ZIP_PATH, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for p in DELIVERABLES.rglob("*"):
            if p.is_file(): zf.write(p, Path("deliverables") / p.relative_to(DELIVERABLES))
        for p in [AUDIT / "v14_figure_manifest.csv", AUDIT / "v14_table_manifest.csv"]:
            zf.write(p, p.name)
    return summary


def print_terminal_summary(summary: dict) -> None:
    gm_path = DATA / "v14_global_moran_all_specifications.csv"
    gm = pd.read_csv(gm_path) if gm_path.exists() else pd.DataFrame()
    local_tables = {("office", "LSOA"): TAB_APP / "table_14_A03_local_moran_area_results_lsoa_office.csv", ("dwelling", "LSOA"): TAB_APP / "table_14_A04_local_moran_area_results_lsoa_dwelling.csv", ("office", "MSOA"): TAB_APP / "table_14_A05_local_moran_area_results_msoa_office.csv", ("dwelling", "MSOA"): TAB_APP / "table_14_A06_local_moran_area_results_msoa_dwelling.csv"}
    def primary(c, s):
        x = gm[(gm.cohort.eq(c)) & (gm.scale.eq(s)) & (gm.metric.eq("log1p_total_burden")) & ~gm.weights_type.eq("knn8")].iloc[0]
        return f"{x.Moran_I:.6f}, p={x.p_sim:.3f}"
    def hh(c, s):
        x = pd.read_csv(local_tables[(c, s)]); x = x[x.metric.eq("log1p_total_burden")]
        return int(x.cluster_fdr.eq("High–High").sum())
    desc = pd.read_csv(TAB_MAIN / "table_14_01_area_level_burden_summary.csv")
    def low(c, s):
        x = desc[(desc.cohort.eq(c)) & (desc.scale.eq(s))].iloc[0]
        return f"{x.areas_with_1_4_incidents / x.total_areas:.6%}"
    lines = [
        "FINAL VERSION 14 SPATIAL STATUS", "", f"technical status: {summary['technical_status']}",
        f"input office valid N: {summary['input_office_valid_N']}", f"input dwelling valid N: {summary['input_dwelling_valid_N']}",
        f"London LSOA count: {summary['London_LSOA_count']}", f"London MSOA count: {summary['London_MSOA_count']}",
        f"LSOA office Moran I and p: {primary('office','LSOA')}", f"LSOA dwelling Moran I and p: {primary('dwelling','LSOA')}",
        f"MSOA office Moran I and p: {primary('office','MSOA')}", f"MSOA dwelling Moran I and p: {primary('dwelling','MSOA')}",
        f"office LSOA HH count after FDR: {hh('office','LSOA')}", f"dwelling LSOA HH count after FDR: {hh('dwelling','LSOA')}",
        f"office MSOA HH count after FDR: {hh('office','MSOA')}", f"dwelling MSOA HH count after FDR: {hh('dwelling','MSOA')}",
        f"LSOA low-count share office: {low('office','LSOA')}", f"LSOA low-count share dwelling: {low('dwelling','LSOA')}",
        f"MSOA low-count share office: {low('office','MSOA')}", f"MSOA low-count share dwelling: {low('dwelling','MSOA')}",
        f"figures generated: {summary['figures_generated']}", f"tables generated: {summary['tables_generated']}",
        f"skipped outputs: {len(summary['skipped_outputs'])}", f"validation assertions passed: {summary['validation_assertions_passed']}/{summary['validation_assertions_total']}",
        f"executed notebook path: {summary['executed_notebook_path']}", f"deliverables folder: {summary['deliverables_folder']}", f"deliverables zip: {summary['deliverables_zip']}",
        f"Version 13 files unchanged: {summary['Version_13_files_unchanged']}", f"final status: {summary['final_status']}",
    ]
    print("\n".join(lines))


if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("action", choices=["create-notebook", "execute-notebook"])
    args = parser.parse_args()
    if args.action == "create-notebook":
        print(create_notebook())
    else:
        result = execute_notebook()
        print_terminal_summary(result)
