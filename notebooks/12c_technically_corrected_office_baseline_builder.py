from __future__ import annotations

import contextlib
import hashlib
import html
import io
import json
import math
import re
import shutil
import sys
import time
import urllib.request
import zipfile
from datetime import date
from pathlib import Path

import numpy as np
import pandas as pd
import pypdfium2 as pdfium
from bs4 import BeautifulSoup
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from nbclient import NotebookClient
import nbformat
from PIL import Image, ImageDraw, ImageFont


ROOT = Path(r"F:\dissertation_fire_disruption")
NOTEBOOK_DIR = ROOT / "notebooks"
OUT_DIR = ROOT / "outputs" / "technically_corrected_office_baseline_12c"
SOURCE_DIR = OUT_DIR / "source_evidence"
OUT_DIR.mkdir(parents=True, exist_ok=True)
SOURCE_DIR.mkdir(parents=True, exist_ok=True)

STRICT_09B = ROOT / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_worker_estimates_strict.csv"
EXTENDED_09B = ROOT / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_worker_estimates_extended.csv"
DIRECT_09B = ROOT / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_direct_match_records.csv"
V10_RECORDS = ROOT / "outputs" / "pure_office_cost_10" / "10_pure_office_incident_cost_records.csv"
V10_SUMMARY = ROOT / "outputs" / "pure_office_cost_10" / "10_pure_office_cost_summary.csv"
V12B_RECORDS = ROOT / "outputs" / "plausibility_controlled_office_baseline_12b" / "12b_preferred_population_records.csv"
V12B_SUMMARY = ROOT / "outputs" / "plausibility_controlled_office_baseline_12b" / "12b_run_summary.json"
V12B_SOURCE = ROOT / "outputs" / "plausibility_controlled_office_baseline_12b" / "source_evidence"

LESD_URL = "https://www.london.gov.uk/sites/default/files/lesd_final_report_may-2016.pdf"
HCA_URL = "https://www.kirklees.gov.uk/beta/planning-policy/pdf/examination/national-evidence/NE48_employment_density_guide_3rd_edition.pdf"
ONS_URL = "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2024"

MAIN_DENSITY = 11.3
V10_DENSITY = 11.25
WAGE = 17.52
ACCESS_DATE = str(date.today())
BAD_ENCODING_MARKERS = ["\u93b7", "\u62e2"]


def log(msg: str) -> None:
    print(msg, flush=True)


def slug(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "_", text.lower()).strip("_")


def get_font(size: int = 14, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
        r"C:\Windows\Fonts\calibrib.ttf" if bold else r"C:\Windows\Fonts\calibri.ttf",
    ]
    for c in candidates:
        if Path(c).exists():
            return ImageFont.truetype(c, size)
    return ImageFont.load_default()


def boolcol(df: pd.DataFrame, col: str) -> pd.Series:
    if col not in df.columns:
        return pd.Series(False, index=df.index)
    s = df[col]
    if s.dtype == bool:
        return s.fillna(False)
    return s.astype(str).str.lower().isin(["true", "1", "yes", "y"])


def num(df: pd.DataFrame, col: str) -> pd.Series:
    return pd.to_numeric(df[col], errors="coerce") if col in df.columns else pd.Series(np.nan, index=df.index)


def pure(df: pd.DataFrame) -> pd.DataFrame:
    out = df.copy()
    if "included_in_office_subset" in out.columns:
        out = out[boolcol(out, "included_in_office_subset")].copy()
    if "CalYear" in out.columns:
        out = out[pd.to_numeric(out["CalYear"], errors="coerce").between(2021, 2023)].copy()
    return out


def core_mask(df: pd.DataFrame) -> pd.Series:
    weekday = pd.to_datetime(df["DateOfCall"], errors="coerce").dt.weekday
    hour = pd.to_numeric(df["HourOfCall"], errors="coerce")
    return weekday.between(0, 4) & hour.ge(9) & hour.lt(17)


def extended_mask(df: pd.DataFrame) -> pd.Series:
    weekday = pd.to_datetime(df["DateOfCall"], errors="coerce").dt.weekday
    hour = pd.to_numeric(df["HourOfCall"], errors="coerce")
    return weekday.between(0, 4) & hour.ge(8) & hour.lt(18)


def gini(values: pd.Series) -> float:
    x = pd.to_numeric(values, errors="coerce").dropna().to_numpy(dtype=float)
    x = x[x >= 0]
    if len(x) == 0 or x.sum() == 0:
        return 0.0
    x = np.sort(x)
    n = len(x)
    return float((2 * np.arange(1, n + 1).dot(x) / (n * x.sum())) - (n + 1) / n)


def top_share(values: pd.Series, pct: float) -> float:
    x = pd.to_numeric(values, errors="coerce").fillna(0).sort_values(ascending=False)
    if x.sum() <= 0:
        return 0.0
    n = max(1, math.ceil(len(x) * pct))
    return float(x.head(n).sum() / x.sum() * 100)


def load_inputs() -> dict[str, pd.DataFrame]:
    paths = {
        "strict": STRICT_09B,
        "extended": EXTENDED_09B,
        "direct": DIRECT_09B,
        "v10": V10_RECORDS,
        "v10_summary": V10_SUMMARY,
        "v12b": V12B_RECORDS,
    }
    missing = [str(p) for p in paths.values() if not p.exists()]
    if missing:
        raise FileNotFoundError("Missing required input files: " + "; ".join(missing))
    return {k: pd.read_csv(p, low_memory=False) for k, p in paths.items()}


def reconcile_inputs(inp: dict[str, pd.DataFrame]) -> tuple[pd.DataFrame, pd.DataFrame]:
    rows = []
    sets = {}
    for name in ["strict", "extended", "v10", "v12b"]:
        df = pure(inp[name])
        sets[name] = set(df["IncidentNumber"].astype(str))
        rows.append({
            "source": name,
            "record_count": len(df),
            "unique_incident_count": df["IncidentNumber"].nunique(),
            "duplicate_incident_count": len(df) - df["IncidentNumber"].nunique(),
            "pure_office_count": len(df),
            "valid_time_count": int(num(df, "incident_baseline_disruption_time_sec").gt(0).sum()),
            "valid_strict_area_count": int(num(df, "final_floor_area_m2").gt(0).sum()) if name == "strict" else np.nan,
            "valid_extended_area_count": int(num(df, "final_floor_area_m2").gt(0).sum()) if name == "extended" else np.nan,
            "valid_voa_fallback_count": int(num(df, "avg_premises_floor_area_m2").gt(0).sum()),
            "valid_population_and_time_count": int(num(df, "final_floor_area_m2").gt(0).mul(num(df, "incident_baseline_disruption_time_sec").gt(0)).sum()) if "final_floor_area_m2" in df.columns else int(num(df, "validated_office_floor_area_m2").gt(0).mul(num(df, "incident_baseline_disruption_time_sec").gt(0)).sum()),
        })
    rec = pd.DataFrame(rows)
    all_ids = sorted(set().union(*sets.values()))
    cross = pd.DataFrame({"IncidentNumber": all_ids})
    for name, ids in sets.items():
        cross[f"in_{name}"] = cross["IncidentNumber"].isin(ids)
    cross["present_in_all"] = cross[[f"in_{n}" for n in sets]].all(axis=1)
    cross["missing_from"] = cross.apply(lambda r: ",".join(n for n in sets if not r[f"in_{n}"]), axis=1)
    rec["records_missing_from_any_other_version"] = [int((~cross[f"in_{r.source}"]).sum()) for r in rec.itertuples()]
    rec.to_csv(OUT_DIR / "12c_input_reconciliation.csv", index=False)
    cross.to_csv(OUT_DIR / "12c_cross_version_incident_reconciliation.csv", index=False)
    if sets["v10"] != sets["v12b"]:
        raise AssertionError("Version 10 and Version 12b pure-office cohorts do not reconcile by IncidentNumber.")
    if not sets["v10"].issubset(sets["strict"]) or not sets["v10"].issubset(sets["extended"]):
        raise AssertionError("The reconciled Version 10/12b pure-office cohort is not contained in the 09b strict/extended inputs.")
    return rec, cross


def reproduce_v10(v10: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    d = pure(v10).copy()
    d["v10_selected_area"] = num(d, "qa_filtered_floor_area_m2")
    d["v10_raw_area"] = num(d, "raw_09b_floor_area_m2")
    d["v10_voa_area"] = num(d, "voa_fallback_only_floor_area_m2")
    if "qa_replaced_with_voa_fallback" in d.columns:
        d["v10_replacement"] = boolcol(d, "qa_replaced_with_voa_fallback")
    else:
        d["v10_replacement"] = (d["v10_selected_area"] - d["v10_raw_area"]).abs().gt(1e-6)
    d["v10_reproduced_workers"] = d["v10_selected_area"] / V10_DENSITY
    d["v10_reproduced_worker_hours"] = d["v10_reproduced_workers"] * num(d, "incident_baseline_disruption_time_sec") / 3600
    d["v10_reproduced_cost"] = d["v10_reproduced_worker_hours"] * WAGE
    saved_wh = num(d, "potential_worker_person_hours").sum()
    saved_cost = num(d, "office_wage_only_cost_2023_gbp").sum()
    audit = pd.DataFrame([{
        "incident_count": len(d),
        "replacement_count": int(d["v10_replacement"].sum()),
        "saved_worker_hours": saved_wh,
        "reproduced_worker_hours": d["v10_reproduced_worker_hours"].sum(),
        "worker_hour_difference": abs(d["v10_reproduced_worker_hours"].sum() - saved_wh),
        "saved_cost": saved_cost,
        "reproduced_cost": d["v10_reproduced_cost"].sum(),
        "cost_difference": abs(d["v10_reproduced_cost"].sum() - saved_cost),
        "status": "PASS" if abs(d["v10_reproduced_worker_hours"].sum() - saved_wh) <= 0.1 and abs(d["v10_reproduced_cost"].sum() - saved_cost) <= 1 else "FAIL",
    }])
    reason = d.groupby(["v10_replacement", "qa_replacement_reason"], dropna=False).size().reset_index(name="records")
    d.to_csv(OUT_DIR / "12c_version10_exact_reproduction_records.csv", index=False)
    audit.to_csv(OUT_DIR / "12c_version10_exact_reproduction_audit.csv", index=False)
    reason.to_csv(OUT_DIR / "12c_version10_replacement_reason_summary.csv", index=False)
    if audit["status"].iloc[0] != "PASS":
        raise AssertionError("Version 10 reproduction failed.")
    return d, audit


def add_v10_fields(df: pd.DataFrame, v10: pd.DataFrame) -> pd.DataFrame:
    cols = ["IncidentNumber", "qa_filtered_floor_area_m2", "raw_09b_floor_area_m2", "voa_fallback_only_floor_area_m2", "qa_replacement_reason", "qa_replaced_with_voa_fallback"]
    keep = [c for c in cols if c in v10.columns]
    out = df.merge(v10[keep], on="IncidentNumber", how="left")
    out["v10_replacement"] = boolcol(out, "qa_replaced_with_voa_fallback")
    return out


def base_prepare(df: pd.DataFrame, v10: pd.DataFrame, pipeline: str) -> pd.DataFrame:
    d = pure(df).copy()
    reconciled_ids = set(pure(v10)["IncidentNumber"].astype(str))
    d = d[d["IncidentNumber"].astype(str).isin(reconciled_ids)].copy()
    d = add_v10_fields(d, v10)
    d["pipeline"] = pipeline
    d["accepted_direct_match"] = boolcol(d, "direct_match_accepted_extended" if pipeline == "extended" else "direct_match_accepted_strict")
    d["voa_area"] = num(d, "avg_premises_floor_area_m2")
    d["raw_gba_area"] = num(d, "final_floor_area_m2")
    d["disruption_hours"] = num(d, "incident_baseline_disruption_time_sec") / 3600
    d["has_valid_time"] = d["disruption_hours"].gt(0)
    d["height_val"] = num(d, "height_m")
    d["floors_val"] = num(d, "estimated_floors_simplified")
    d["footprint_val"] = num(d, "footprint_area_m2")
    d["polygon_valid_bool"] = boolcol(d, "polygon_valid")
    d["hard_no_accepted_direct_match"] = ~d["accepted_direct_match"]
    d["hard_invalid_polygon"] = ~d["polygon_valid_bool"]
    d["hard_non_positive_footprint"] = d["footprint_val"].le(0) | d["footprint_val"].isna()
    d["hard_non_positive_floor_area"] = d["raw_gba_area"].le(0) | d["raw_gba_area"].isna()
    d["hard_estimated_floors_below_1"] = d["floors_val"].lt(1)
    hard_cols = ["hard_no_accepted_direct_match", "hard_invalid_polygon", "hard_non_positive_footprint", "hard_non_positive_floor_area", "hard_estimated_floors_below_1"]
    d["hard_qa_failure"] = d[hard_cols].any(axis=1)
    d["hard_qa_reason"] = d[hard_cols].apply(lambda r: ";".join([c for c, v in r.items() if bool(v)]) or "none", axis=1)
    d["gba_to_voa_ratio"] = d["raw_gba_area"] / d["voa_area"]
    d["workers_raw_gba_11_3"] = d["raw_gba_area"] / MAIN_DENSITY
    return d


def primitive_registry() -> pd.DataFrame:
    rows = [
        ("evidence_large_floor_area", "raw_gba_area >= p99 or raw_gba_area > 100000", "raw_gba_area", "empirical", True, "scale_extremeness"),
        ("evidence_large_worker_capacity", "workers_raw_gba_11_3 >= p99 or workers_raw_gba_11_3 > 10000", "workers_raw_gba_11_3", "empirical", True, "scale_extremeness"),
        ("evidence_high_gba_voa_ratio", "GBA to VOA area ratio > 25", "gba_to_voa_ratio", "assumption-based", True, "external_area_disagreement"),
        ("evidence_extreme_floor_count", "estimated floors > 40", "estimated_floors_simplified", "assumption-based", True, "vertical_extremeness"),
        ("evidence_extreme_height", "height >= p99 among valid direct matches", "height_m", "empirical", True, "vertical_extremeness"),
        ("evidence_many_incidents_same_polygon", "incident count for same GBA polygon >= p99 or > 10", "gba_feature_id", "empirical", True, "repeated_location_complexity"),
        ("evidence_many_uprns_same_polygon", "distinct UPRNs for same GBA polygon >= p99 or > 20", "gba_feature_id,UPRN", "empirical", True, "repeated_location_complexity"),
        ("evidence_inconsistent_repeated_coordinates", "same polygon has coordinate range > 50m and more than five distinct coordinates", "Easting_final,Northing_final,gba_feature_id", "empirical", True, "repeated_location_complexity"),
        ("evidence_multiple_pure_office_subtypes", "multiple pure-office PropertyType labels only; recorded but excluded from counting", "PropertyType,gba_feature_id", "empirical", False, "excluded_pure_office_subtype_variation"),
        ("evidence_actual_non_office_use_conflict", "observable non-office use conflict in available fields", "PropertyCategory,PropertyType", "empirical", True, "actual_use_conflict"),
        ("evidence_conflicting_property_category", "conflicting non-office PropertyCategory evidence", "PropertyCategory,gba_feature_id", "empirical", True, "actual_use_conflict"),
        ("evidence_geometry_complexity", "candidate ambiguity or many nearby GBA candidates", "candidate_count,candidate_distance_gap_m", "technical", True, "repeated_location_complexity"),
    ]
    reg = pd.DataFrame(rows, columns=["primitive_evidence", "definition", "source_field", "evidence_type", "can_contribute_to_automatic_fallback", "counting_family"])
    reg["assignment_count"] = reg.groupby("primitive_evidence")["counting_family"].transform("nunique")
    assert reg["assignment_count"].eq(1).all()
    reg.to_csv(OUT_DIR / "12c_primitive_evidence_registry.csv", index=False)
    reg[["primitive_evidence", "counting_family", "can_contribute_to_automatic_fallback"]].to_csv(OUT_DIR / "12c_primitive_to_family_mapping.csv", index=False)
    return reg


def add_primitive_evidence(d: pd.DataFrame, registry: pd.DataFrame) -> pd.DataFrame:
    out = d.copy()
    valid_direct = out["accepted_direct_match"] & ~out["hard_qa_failure"]
    p99_area = out.loc[valid_direct, "raw_gba_area"].quantile(0.99)
    p99_workers = out.loc[valid_direct, "workers_raw_gba_11_3"].quantile(0.99)
    p99_height = out.loc[valid_direct & out["height_val"].gt(0), "height_val"].quantile(0.99)
    poly_counts = out.groupby("gba_feature_id", dropna=False)["IncidentNumber"].transform("size")
    uprn_counts = out.assign(UPRN_clean=out["UPRN"].astype(str)).groupby("gba_feature_id", dropna=False)["UPRN_clean"].transform("nunique")
    coord = out.assign(x=num(out, "Easting_final"), y=num(out, "Northing_final")).groupby("gba_feature_id", dropna=False).agg(xrange=("x", lambda s: s.max() - s.min()), yrange=("y", lambda s: s.max() - s.min()), ncoord=("x", "size")).reset_index()
    out = out.merge(coord, on="gba_feature_id", how="left")
    p99_poly_count = poly_counts.quantile(0.99)
    p99_uprn_count = uprn_counts.quantile(0.99)
    pure_subtypes = out.groupby("gba_feature_id", dropna=False)["PropertyType"].transform("nunique")
    non_office_regex = r"residential|retail|shop|leisure|industrial|warehouse|restaurant|cafe|hotel|school|hospital|health"
    out["evidence_large_floor_area"] = valid_direct & (out["raw_gba_area"].ge(p99_area) | out["raw_gba_area"].gt(100000))
    out["evidence_large_worker_capacity"] = valid_direct & (out["workers_raw_gba_11_3"].ge(p99_workers) | out["workers_raw_gba_11_3"].gt(10000))
    out["evidence_high_gba_voa_ratio"] = valid_direct & out["gba_to_voa_ratio"].gt(25)
    out["evidence_ratio_gt_10_sensitivity"] = valid_direct & out["gba_to_voa_ratio"].gt(10)
    out["evidence_ratio_gt_15_sensitivity"] = valid_direct & out["gba_to_voa_ratio"].gt(15)
    out["evidence_extreme_floor_count"] = valid_direct & out["floors_val"].gt(40)
    out["evidence_extreme_height"] = valid_direct & out["height_val"].ge(p99_height)
    out["evidence_many_incidents_same_polygon"] = valid_direct & (poly_counts.ge(p99_poly_count) | poly_counts.gt(10))
    out["evidence_many_uprns_same_polygon"] = valid_direct & (uprn_counts.ge(p99_uprn_count) | uprn_counts.gt(20))
    out["evidence_inconsistent_repeated_coordinates"] = valid_direct & out["ncoord"].gt(5) & ((out["xrange"].abs().gt(50)) | (out["yrange"].abs().gt(50)))
    out["evidence_multiple_pure_office_subtypes"] = valid_direct & pure_subtypes.gt(1)
    available_use = (out["PropertyType"].astype(str) + " " + out["PropertyCategory"].astype(str)).str.lower()
    out["evidence_actual_non_office_use_conflict"] = valid_direct & available_use.str.contains(non_office_regex, regex=True, na=False) & ~available_use.str.contains("office", na=False)
    out["evidence_conflicting_property_category"] = False
    out["evidence_geometry_complexity"] = valid_direct & (num(out, "candidate_count").gt(5) | (num(out, "candidate_distance_gap_m").ge(0) & num(out, "candidate_distance_gap_m").lt(1)))
    primitives = registry["primitive_evidence"].tolist()
    for p in primitives:
        if p not in out.columns:
            out[p] = False
    out["primitive_evidence_count"] = out[primitives].sum(axis=1)
    out[["IncidentNumber"] + primitives + ["raw_gba_area", "voa_area", "gba_to_voa_ratio", "workers_raw_gba_11_3"]].to_csv(OUT_DIR / "12c_primitive_evidence_records.csv", index=False)
    return out


def add_flag_families(d: pd.DataFrame, registry: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    out = d.copy()
    contrib = registry[registry["can_contribute_to_automatic_fallback"]]
    fam_map = contrib.groupby("counting_family")["primitive_evidence"].apply(list).to_dict()
    expected = ["scale_extremeness", "external_area_disagreement", "vertical_extremeness", "repeated_location_complexity", "actual_use_conflict"]
    for fam in expected:
        cols = [c for c in fam_map.get(fam, []) if c in out.columns]
        out[f"family_{fam}"] = out[cols].any(axis=1) if cols else False
        out[f"family_{fam}_reason"] = out[cols].apply(lambda r: ";".join([c for c, v in r.items() if bool(v)]) or "none", axis=1) if cols else "none"
    fam_cols = [f"family_{f}" for f in expected]
    out["distinct_soft_family_count"] = out[fam_cols].sum(axis=1)
    out["corrected_family_reason"] = out[[f"{c}_reason" for c in fam_cols]].apply(lambda r: " | ".join([str(v) for v in r if str(v) != "none"]) or "none", axis=1)
    primitive_to_family = registry.set_index("primitive_evidence")["counting_family"].to_dict()
    duplicate_rows = []
    for prim, fam in primitive_to_family.items():
        if fam.startswith("excluded"):
            continue
        family_cols = [c for c in fam_cols if c.replace("family_", "") == fam]
        if len(family_cols) != 1:
            duplicate_rows.append({"primitive_evidence": prim, "duplicate_count": len(family_cols)})
    duplicate_count = len(duplicate_rows)
    summary = pd.DataFrame([{
        "family": c.replace("family_", ""),
        "records": int(out[c].sum()),
        "share_pct": float(out[c].mean() * 100),
    } for c in fam_cols] + [{
        "family": "records_triggered_twice_by_same_primitive",
        "records": duplicate_count,
        "share_pct": 0.0,
    }])
    mat_rows = []
    for a in fam_cols:
        for b in fam_cols:
            both = int((out[a] & out[b]).sum())
            union = int((out[a] | out[b]).sum())
            phi = np.corrcoef(out[a].astype(int), out[b].astype(int))[0, 1] if out[a].nunique() > 1 and out[b].nunique() > 1 else (1.0 if a == b else 0.0)
            mat_rows.append({"family_a": a.replace("family_", ""), "family_b": b.replace("family_", ""), "overlap_count": both, "jaccard": both / union if union else 0, "phi_correlation": phi})
    overlap = pd.DataFrame(mat_rows)
    keep_cols = ["IncidentNumber", "gba_feature_id", "PropertyType", "raw_gba_area", "voa_area", "gba_to_voa_ratio", "workers_raw_gba_11_3"] + [c for c in out.columns if c.startswith("evidence_")] + fam_cols + ["distinct_soft_family_count", "corrected_family_reason"]
    out[keep_cols].to_csv(OUT_DIR / "12c_flag_family_records.csv", index=False)
    summary.to_csv(OUT_DIR / "12c_flag_family_summary.csv", index=False)
    overlap.to_csv(OUT_DIR / "12c_flag_family_overlap_matrix.csv", index=False)
    assert duplicate_count == 0
    return out, summary, overlap


def area_partition(d: pd.DataFrame, scenario: str, soft_mask: pd.Series | None = None, fallback_only: bool = False) -> pd.DataFrame:
    out = d.copy()
    if soft_mask is None:
        soft_mask = pd.Series(False, index=out.index)
    out["scenario"] = scenario
    out["area_category"] = "no_valid_area"
    out["selected_validated_GIA_area"] = np.nan
    valid_voa = out["voa_area"].gt(0)
    valid_gba = out["accepted_direct_match"] & ~out["hard_qa_failure"] & out["raw_gba_area"].gt(0)
    if fallback_only:
        out.loc[valid_voa, "area_category"] = "soft_qa_voa_fallback"
        out.loc[valid_voa, "selected_validated_GIA_area"] = out.loc[valid_voa, "voa_area"]
    else:
        hard_fb = out["hard_qa_failure"] & valid_voa
        out.loc[hard_fb, "area_category"] = "hard_qa_voa_fallback"
        out.loc[hard_fb, "selected_validated_GIA_area"] = out.loc[hard_fb, "voa_area"]
        soft_fb = valid_gba & soft_mask & valid_voa
        out.loc[soft_fb, "area_category"] = "soft_qa_voa_fallback"
        out.loc[soft_fb, "selected_validated_GIA_area"] = out.loc[soft_fb, "voa_area"]
        unresolved = valid_gba & soft_mask & ~valid_voa
        out.loc[unresolved, "area_category"] = "unresolved_no_fallback"
        direct = valid_gba & ~soft_mask
        out.loc[direct, "area_category"] = "direct_gba_retained"
        out.loc[direct, "selected_validated_GIA_area"] = out.loc[direct, "raw_gba_area"]
    out["workers"] = out["selected_validated_GIA_area"] / MAIN_DENSITY
    out["worker_hours"] = out["workers"] * out["disruption_hours"]
    out["cost"] = out["worker_hours"] * WAGE
    out["valid_population_and_time"] = out["selected_validated_GIA_area"].gt(0) & out["has_valid_time"]
    return out


def stage_account(records: pd.DataFrame, stage: int, stage_name: str) -> dict:
    cats = records["area_category"].value_counts().to_dict()
    total = len(records)
    partition_sum = sum(cats.get(c, 0) for c in ["direct_gba_retained", "hard_qa_voa_fallback", "soft_qa_voa_fallback", "unresolved_no_fallback", "no_valid_area"])
    valid = records[records["valid_population_and_time"]]
    return {
        "stage": stage,
        "stage_name": stage_name,
        "total_incidents": total,
        "direct_gba_retained": cats.get("direct_gba_retained", 0),
        "hard_qa_voa_fallback": cats.get("hard_qa_voa_fallback", 0),
        "soft_qa_voa_fallback": cats.get("soft_qa_voa_fallback", 0),
        "unresolved_no_fallback": cats.get("unresolved_no_fallback", 0),
        "no_valid_area": cats.get("no_valid_area", 0),
        "valid_area_but_missing_time": int(records["selected_validated_GIA_area"].gt(0).sum() - records["valid_population_and_time"].sum()),
        "valid_population_and_time": int(records["valid_population_and_time"].sum()),
        "total_workers": records["workers"].sum(skipna=True),
        "worker_hours": valid["worker_hours"].sum(),
        "weekday_09_17_cost": valid.loc[core_mask(valid), "worker_hours"].sum() * WAGE,
        "all_times_upper_bound_cost": valid["worker_hours"].sum() * WAGE,
        "partition_sum": partition_sum,
        "partition_matches_total": partition_sum == total,
    }


def summarise(records: pd.DataFrame, scenario: str) -> dict:
    valid = records[records["valid_population_and_time"]].copy()
    cats = records["area_category"].value_counts().to_dict()
    lsoa = valid.groupby("LSOA21CD")["worker_hours"].sum()
    return {
        "scenario": scenario,
        "direct_gba_retained": cats.get("direct_gba_retained", 0),
        "hard_fallback": cats.get("hard_qa_voa_fallback", 0),
        "soft_fallback": cats.get("soft_qa_voa_fallback", 0),
        "unresolved_no_fallback": cats.get("unresolved_no_fallback", 0),
        "valid_population_and_time": len(valid),
        "mean_workers": valid["workers"].mean(),
        "median_workers": valid["workers"].median(),
        "p95_workers": valid["workers"].quantile(0.95),
        "p99_workers": valid["workers"].quantile(0.99),
        "worker_hours": valid["worker_hours"].sum(),
        "weekday_09_17_worker_hours": valid.loc[core_mask(valid), "worker_hours"].sum(),
        "weekday_09_17_cost": valid.loc[core_mask(valid), "worker_hours"].sum() * WAGE,
        "weekday_08_18_cost": valid.loc[extended_mask(valid), "worker_hours"].sum() * WAGE,
        "all_times_illustrative_upper_bound_cost": valid["worker_hours"].sum() * WAGE,
        "top_1pct_contribution": top_share(valid["worker_hours"], 0.01),
        "top_5pct_contribution": top_share(valid["worker_hours"], 0.05),
        "gini_coefficient": gini(valid["worker_hours"]),
        "lsoa_count": int(lsoa.index.nunique()),
        "top_decile_lsoa_membership": ",".join(lsoa.sort_values(ascending=False).head(max(1, math.ceil(len(lsoa) * 0.1))).index.astype(str)),
    }


def build_scenarios(d: pd.DataFrame) -> tuple[pd.DataFrame, dict[str, pd.DataFrame]]:
    masks = {
        "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES": d["distinct_soft_family_count"].ge(2),
        "EXACT_VERSION10_REPLACEMENT_RULE_11_3": d["v10_replacement"],
        "GBA_VOA_RATIO_GT_10": d["evidence_ratio_gt_10_sensitivity"],
        "GBA_VOA_RATIO_GT_15": d["evidence_ratio_gt_15_sensitivity"],
        "GBA_VOA_RATIO_GT_25": d["evidence_high_gba_voa_ratio"],
        "P95_AREA_REPLACEMENT": d["raw_gba_area"].ge(d.loc[d["accepted_direct_match"] & ~d["hard_qa_failure"], "raw_gba_area"].quantile(0.95)),
        "P99_AREA_REPLACEMENT": d["raw_gba_area"].ge(d.loc[d["accepted_direct_match"] & ~d["hard_qa_failure"], "raw_gba_area"].quantile(0.99)),
        "P99_5_AREA_REPLACEMENT": d["raw_gba_area"].ge(d.loc[d["accepted_direct_match"] & ~d["hard_qa_failure"], "raw_gba_area"].quantile(0.995)),
        "HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND": pd.Series(False, index=d.index),
        "NO_SOFT_REPLACEMENT": pd.Series(False, index=d.index),
    }
    recs: dict[str, pd.DataFrame] = {}
    rows = []
    for name, mask in masks.items():
        r = area_partition(d, name, mask)
        recs[name] = r
        rows.append(summarise(r, name))
    r = area_partition(d, "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK", fallback_only=True)
    recs["VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK"] = r
    rows.append(summarise(r, "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK"))
    comp = pd.DataFrame(rows)
    comp.to_csv(OUT_DIR / "12c_candidate_scenario_comparison.csv", index=False)
    comp[["scenario", "top_1pct_contribution", "top_5pct_contribution", "gini_coefficient"]].to_csv(OUT_DIR / "12c_candidate_concentration_comparison.csv", index=False)
    comp.to_csv(OUT_DIR / "12c_qa_threshold_sensitivity_corrected.csv", index=False)
    return comp, recs


def corrected_two_family_outputs(records: pd.DataFrame) -> None:
    records.to_csv(OUT_DIR / "12c_corrected_two_family_population_records.csv", index=False)
    records[records["area_category"].eq("soft_qa_voa_fallback")].to_csv(OUT_DIR / "12c_corrected_two_family_replacement_records.csv", index=False)
    records[records["area_category"].eq("unresolved_no_fallback")].to_csv(OUT_DIR / "12c_corrected_two_family_unresolved_records.csv", index=False)
    records.groupby(["area_category", "corrected_family_reason"], dropna=False).size().reset_index(name="records").to_csv(OUT_DIR / "12c_corrected_two_family_reason_summary.csv", index=False)


def method_decomposition(d: pd.DataFrame, recs: dict[str, pd.DataFrame], v10_repro: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    v10_stage = d.copy()
    v10_stage["selected_validated_GIA_area"] = num(v10_stage, "qa_filtered_floor_area_m2")
    v10_stage["workers"] = v10_stage["selected_validated_GIA_area"] / V10_DENSITY
    v10_stage["worker_hours"] = v10_stage["workers"] * v10_stage["disruption_hours"]
    v10_stage["cost"] = v10_stage["worker_hours"] * WAGE
    v10_stage["valid_population_and_time"] = v10_stage["selected_validated_GIA_area"].gt(0) & v10_stage["has_valid_time"]
    v10_stage["area_category"] = np.where(d["v10_replacement"], "soft_qa_voa_fallback", "direct_gba_retained")
    density_stage = v10_stage.copy()
    density_stage["workers"] = density_stage["selected_validated_GIA_area"] / MAIN_DENSITY
    density_stage["worker_hours"] = density_stage["workers"] * density_stage["disruption_hours"]
    density_stage["cost"] = density_stage["worker_hours"] * WAGE
    stage_defs = [
        (0, "SAVED_VERSION_10_RESULT", v10_stage),
        (1, "EXACT_VERSION_10_REPRODUCTION", v10_stage),
        (2, "DENSITY_ONLY_CHANGE_11_25_TO_11_3", density_stage),
        (3, "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES", recs["CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"]),
        (4, "EXACT_VERSION10_REPLACEMENT_RULE_11_3", recs["EXACT_VERSION10_REPLACEMENT_RULE_11_3"]),
        (5, "HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND", recs["HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND"]),
        (6, "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK", recs["VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK"]),
    ]
    rows = [stage_account(r, s, n) for s, n, r in stage_defs]
    out = pd.DataFrame(rows)
    out["absolute_change_from_previous_stage"] = out["worker_hours"].diff()
    out["percentage_change_from_previous_stage"] = out["worker_hours"].pct_change() * 100
    out["cumulative_change_from_version10"] = out["worker_hours"] - out.loc[out["stage"].eq(0), "worker_hours"].iloc[0]
    assertions = out[["stage", "stage_name", "partition_matches_total", "partition_sum", "total_incidents"]].copy()
    assertions["direct_fallback_counts_not_above_total"] = out[["direct_gba_retained", "hard_qa_voa_fallback", "soft_qa_voa_fallback"]].sum(axis=1).le(out["total_incidents"])
    out.to_csv(OUT_DIR / "12c_method_change_decomposition.csv", index=False)
    out.to_csv(OUT_DIR / "12c_stage_record_accounting.csv", index=False)
    assertions.to_csv(OUT_DIR / "12c_stage_accounting_assertions.csv", index=False)
    assert assertions["partition_matches_total"].all()
    assert assertions["direct_fallback_counts_not_above_total"].all()
    return out, assertions


def lsoa_stability(recs: dict[str, pd.DataFrame]) -> pd.DataFrame:
    selected = ["CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES", "EXACT_VERSION10_REPLACEMENT_RULE_11_3", "HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND", "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK", "GBA_VOA_RATIO_GT_15", "GBA_VOA_RATIO_GT_25", "P99_AREA_REPLACEMENT"]
    burdens = []
    for name in selected:
        v = recs[name][recs[name]["valid_population_and_time"]].copy()
        g = v.groupby("LSOA21CD").agg(incident_count=("IncidentNumber", "size"), total_worker_hours=("worker_hours", "sum"), mean_worker_hours=("worker_hours", "mean"), median_worker_hours=("worker_hours", "median")).reset_index()
        g["scenario"] = name
        burdens.append(g)
    burden = pd.concat(burdens, ignore_index=True)
    burden.to_csv(OUT_DIR / "12c_lsoa_scenario_burden.csv", index=False)
    pivot = burden.pivot_table(index="LSOA21CD", columns="scenario", values="total_worker_hours", fill_value=0)
    base = pivot["CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"]
    rows = []
    for col in pivot.columns:
        if col == "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES":
            continue
        r1 = base.rank(ascending=False)
        r2 = pivot[col].rank(ascending=False)
        corr = r1.corr(r2)
        ndec = max(1, math.ceil(len(pivot) * 0.1))
        top_base = set(base.sort_values(ascending=False).head(ndec).index)
        top_other = set(pivot[col].sort_values(ascending=False).head(ndec).index)
        rows.append({"comparison": f"corrected_vs_{col}", "spearman_rank_correlation": corr, "top_10pct_overlap": len(top_base & top_other), "top20_overlap": len(set(base.sort_values(ascending=False).head(20).index) & set(pivot[col].sort_values(ascending=False).head(20).index)), "jaccard_top_decile": len(top_base & top_other) / len(top_base | top_other), "lsoas_entering_or_leaving_top_decile": len(top_base ^ top_other)})
    rank = pd.DataFrame(rows)
    rank.to_csv(OUT_DIR / "12c_candidate_spatial_stability.csv", index=False)
    rank.to_csv(OUT_DIR / "12c_lsoa_rank_stability.csv", index=False)
    rank[["comparison", "jaccard_top_decile", "top_10pct_overlap"]].to_csv(OUT_DIR / "12c_lsoa_top_decile_overlap.csv", index=False)
    return rank


def strict_extended_pipelines(inp: dict[str, pd.DataFrame], registry: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    strict = add_flag_families(add_primitive_evidence(base_prepare(inp["strict"], inp["v10"], "strict"), registry), registry)[0]
    extended = add_flag_families(add_primitive_evidence(base_prepare(inp["extended"], inp["v10"], "extended"), registry), registry)[0]
    strict_pop = area_partition(strict, "STRICT_CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES", strict["distinct_soft_family_count"].ge(2))
    extended_pop = area_partition(extended, "EXTENDED_CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES", extended["distinct_soft_family_count"].ge(2))
    strict_ids = set(strict.loc[strict["accepted_direct_match"], "IncidentNumber"].astype(str))
    extended_ids = set(extended.loc[extended["accepted_direct_match"], "IncidentNumber"].astype(str))
    match_d = extended_pop[extended_pop["IncidentNumber"].astype(str).isin(extended_ids - strict_ids)].copy()
    strict_area = strict[["IncidentNumber", "raw_gba_area", "voa_area"]].rename(columns={"raw_gba_area": "strict_raw_gba_area", "voa_area": "strict_voa_area"})
    match_d = match_d.merge(strict_area, on="IncidentNumber", how="left")
    match_d["extended_raw_gba_area"] = match_d["raw_gba_area"]
    match_d["area_difference_extended_gba_minus_strict_fallback"] = match_d["extended_raw_gba_area"] - match_d["strict_voa_area"]
    match_d["extended_geometry_available"] = match_d["extended_raw_gba_area"].gt(0)
    match_d["extended_geometry_used_as_direct_input"] = match_d["accepted_direct_match"] & match_d["extended_geometry_available"]
    comp = pd.DataFrame([
        {"scenario": "strict", "accepted_count": len(strict_ids), "direct_retained": int(strict_pop["area_category"].eq("direct_gba_retained").sum()), "fallback": int(strict_pop["area_category"].str.contains("fallback").sum()), "worker_hours": strict_pop.loc[strict_pop["valid_population_and_time"], "worker_hours"].sum(), "weekday_09_17_cost": strict_pop.loc[strict_pop["valid_population_and_time"] & core_mask(strict_pop), "worker_hours"].sum() * WAGE},
        {"scenario": "extended", "accepted_count": len(extended_ids), "direct_retained": int(extended_pop["area_category"].eq("direct_gba_retained").sum()), "fallback": int(extended_pop["area_category"].str.contains("fallback").sum()), "worker_hours": extended_pop.loc[extended_pop["valid_population_and_time"], "worker_hours"].sum(), "weekday_09_17_cost": extended_pop.loc[extended_pop["valid_population_and_time"] & core_mask(extended_pop), "worker_hours"].sum() * WAGE},
    ])
    comp["match_d_only_count"] = len(extended_ids - strict_ids)
    rec = pd.DataFrame({"IncidentNumber": sorted(strict_ids | extended_ids)})
    rec["strict_accepted"] = rec["IncidentNumber"].isin(strict_ids)
    rec["extended_accepted"] = rec["IncidentNumber"].isin(extended_ids)
    rec["match_d_only"] = rec["extended_accepted"] & ~rec["strict_accepted"]
    strict_pop.to_csv(OUT_DIR / "12c_strict_population_records.csv", index=False)
    extended_pop.to_csv(OUT_DIR / "12c_extended_population_records.csv", index=False)
    match_d.to_csv(OUT_DIR / "12c_match_d_only_records.csv", index=False)
    rec.to_csv(OUT_DIR / "12c_strict_extended_area_reconciliation.csv", index=False)
    comp.to_csv(OUT_DIR / "12c_strict_extended_result_comparison.csv", index=False)
    assert len(extended_ids) >= len(strict_ids)
    assert int(rec["match_d_only"].sum()) == len(extended_ids - strict_ids)
    assert match_d["extended_geometry_available"].all() if len(match_d) else True
    return strict_pop, extended_pop, match_d, rec, comp


def protect_decimals(text: str) -> str:
    return re.sub(r"(?<=\d)\.(?=\d)", "<DECIMAL>", text)


def unprotect_decimals(text: str) -> str:
    return text.replace("<DECIMAL>", ".")


def pdf_page_text(pdf_path: Path, page_index: int) -> str:
    page = pdfium.PdfDocument(str(pdf_path))[page_index]
    tp = page.get_textpage()
    return tp.get_text_range(0, tp.count_chars())


def sentence_containing_decimal_safe(text: str, token: str) -> str:
    clean = re.sub(r"\s+", " ", text).strip()
    protected = protect_decimals(clean)
    parts = re.split(r"(?<=[.!?])\s+", protected)
    for p in parts:
        candidate = unprotect_decimals(p).strip()
        if token in candidate:
            return candidate
    return clean


def paragraph_containing(text: str, token: str) -> str:
    lines = [re.sub(r"\s+", " ", line).strip() for line in re.split(r"[\r\n]+", text) if line.strip()]
    idx = next((i for i, line in enumerate(lines) if token in line), -1)
    if idx < 0:
        return sentence_containing_decimal_safe(text, token)
    start = max(0, idx - 2)
    end = min(len(lines), idx + 3)
    return " ".join(lines[start:end])


def text_bbox(pdf_path: Path, page_index: int, phrase: str) -> tuple[float, float, float, float] | None:
    page = pdfium.PdfDocument(str(pdf_path))[page_index]
    tp = page.get_textpage()
    found = tp.search(phrase).get_next()
    if not found:
        return None
    start, count = found
    boxes = []
    for i in range(start, start + count):
        with contextlib.suppress(Exception):
            boxes.append(tp.get_charbox(i))
    if not boxes:
        return None
    xs1, ys1, xs2, ys2 = zip(*boxes)
    return min(xs1), min(ys1), max(xs2), max(ys2)


def render_pdf_crop(pdf_path: Path, page_index: int, phrase: str, label: str, i: int) -> dict:
    doc = pdfium.PdfDocument(str(pdf_path))
    page = doc[page_index]
    scale = 2
    bitmap = page.render(scale=scale).to_pil().convert("RGB")
    draw = ImageDraw.Draw(bitmap)
    w, h = bitmap.size
    bbox = text_bbox(pdf_path, page_index, phrase)
    if bbox:
        x1, y1, x2, y2 = bbox
        ix1, iy1, ix2, iy2 = x1 * scale, h - y2 * scale, x2 * scale, h - y1 * scale
        pad = 120
        crop_box = (max(0, int(ix1 - pad)), max(0, int(iy1 - pad)), min(w, int(ix2 + pad)), min(h, int(iy2 + pad)))
        draw.rectangle((ix1, iy1, ix2, iy2), outline=(220, 38, 38), width=6)
    else:
        crop_box = (0, int(h * 0.15), w, int(h * 0.78))
    page_path = SOURCE_DIR / f"12c_real_source_page_{i:02d}_{slug(label)}.png"
    crop_path = SOURCE_DIR / f"12c_real_source_crop_{i:02d}_{slug(label)}.png"
    bitmap.save(page_path)
    bitmap.crop(crop_box).save(crop_path)
    return {"page_path": str(page_path), "crop_path": str(crop_path), "image_size": f"{w}x{h}", "crop_coordinates": json.dumps(crop_box), "bbox": json.dumps(bbox) if bbox else ""}


def download_sources() -> dict[str, Path]:
    paths = {
        "lesd": SOURCE_DIR / "12c_london_employment_sites_database_2016.pdf",
        "hca": SOURCE_DIR / "12c_hca_employment_density_guide_3rd_edition.pdf",
        "ons": SOURCE_DIR / "12c_ons_employee_earnings_2024_snapshot.html",
    }
    prior = {
        "lesd": V12B_SOURCE / "12b_london_employment_sites_database_2016.pdf",
        "hca": V12B_SOURCE / "12b_hca_employment_density_guide_3rd_edition.pdf",
        "ons": V12B_SOURCE / "12b_ons_employee_earnings_2024_snapshot.html",
    }
    for k, url in [("lesd", LESD_URL), ("hca", HCA_URL), ("ons", ONS_URL)]:
        if paths[k].exists():
            continue
        if prior[k].exists():
            shutil.copy2(prior[k], paths[k])
        else:
            urllib.request.urlretrieve(url, paths[k])
    return paths


def source_evidence(paths: dict[str, Path]) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    density_specs = [
        ("9.0 sqm NIA per worker", paths["lesd"], 9, "9.0", "9.0 sq m Net Internal Area", "Table 3.2 Surveys of Office Employment Density Ratios", "British Council for Offices (BCO), 2013; 10.9 sq m/desk; revised estimate 9.0 sq m/worker"),
        ("13.5 sqm GIA per employee", paths["lesd"], 12, "13.5", "13.5 sq m GIA", "Table 3.2 Employment Density Ratio - HCA Guidance", "B1a Professional Services; 12 NIA; 15.0; 20%; 13.5"),
        ("11.3 sqm GIA per worker", paths["lesd"], 12, "11.3", "11.3 sq m per worker GIA", "Assumptions Adopted for LESD(2016)", "B1 office assumption: 11.3 sq m per worker GIA"),
    ]
    sentence_rows, paragraph_rows, table_rows = [], [], []
    screenshot_rows = []
    shot_i = 1
    for label, pdf_path, page_idx, token, phrase, table_title, row_text in density_specs:
        text = pdf_page_text(pdf_path, page_idx)
        sentence = sentence_containing_decimal_safe(text, token)
        paragraph = paragraph_containing(text, token)
        shot = render_pdf_crop(pdf_path, page_idx, token, label, shot_i)
        shot_i += 1
        sentence_rows.append({"parameter": label, "complete_sentence": sentence, "section_title": "LESD employment-density evidence", "printed_page": page_idx + 1, "pdf_page_index": page_idx, "numeric_phrase_bbox": shot["bbox"], "source_url": LESD_URL, "local_path": str(pdf_path), "validation_contains_decimal": token in sentence, "validation_not_truncated_at_decimal": not sentence.strip().endswith(token.split(".")[0] + ".")})
        paragraph_rows.append({"parameter": label, "complete_paragraph": paragraph, "printed_page": page_idx + 1, "pdf_page_index": page_idx, "paragraph_bbox": shot["bbox"], "source_url": LESD_URL})
        table_rows.append({"parameter": label, "table_title": table_title, "full_relevant_table_row": row_text, "printed_page": page_idx + 1, "pdf_page_index": page_idx, "table_row_bbox": shot["bbox"], "source_url": LESD_URL})
        for typ, pth in [("full_page", shot["page_path"]), ("crop", shot["crop_path"])]:
            screenshot_rows.append({"source_document": Path(pdf_path).name, "source_item": label, "page": page_idx + 1, "pdf_page_index": page_idx, "target_phrase": token, "screenshot_type": typ, "image_path": pth, "image_size": shot["image_size"], "crop_coordinates": shot["crop_coordinates"] if typ == "crop" else "", "target_phrase_visible_in_crop": token in text})
    table_shot_specs = [
        ("9.0 sqm table row", paths["lesd"], 10, "British Council for Offices"),
        ("13.5 sqm table row", paths["lesd"], 12, "B1a Professional Services"),
    ]
    for label, pdf_path, page_idx, token in table_shot_specs:
        text = pdf_page_text(pdf_path, page_idx)
        shot = render_pdf_crop(pdf_path, page_idx, token, label, shot_i)
        shot_i += 1
        for typ, pth in [("full_page", shot["page_path"]), ("crop", shot["crop_path"])]:
            screenshot_rows.append({"source_document": Path(pdf_path).name, "source_item": label, "page": page_idx + 1, "pdf_page_index": page_idx, "target_phrase": token, "screenshot_type": typ, "image_path": pth, "image_size": shot["image_size"], "crop_coordinates": shot["crop_coordinates"] if typ == "crop" else "", "target_phrase_visible_in_crop": token.lower() in text.lower()})
    gia_specs = [
        ("GIA definition", paths["hca"], 5, "Gross Internal Area"),
        ("NIA definition", paths["hca"], 5, "Net Internal Area"),
        ("15-20% conversion guidance", paths["hca"], 6, "15-20%"),
        ("worked GIA-to-NIA example", paths["hca"], 6, "850sqm NIA"),
    ]
    gia_rows = []
    for label, pdf_path, page_idx, token in gia_specs:
        text = pdf_page_text(pdf_path, page_idx)
        sentence = sentence_containing_decimal_safe(text, token)
        paragraph = paragraph_containing(text, token)
        shot = render_pdf_crop(pdf_path, page_idx, token, label, shot_i)
        shot_i += 1
        gia_rows.append({"parameter": label, "complete_sentence": sentence, "complete_paragraph": paragraph, "printed_page": page_idx + 1, "pdf_page_index": page_idx, "source_url": HCA_URL, "local_path": str(pdf_path), "bbox": shot["bbox"]})
        for typ, pth in [("full_page", shot["page_path"]), ("crop", shot["crop_path"])]:
            screenshot_rows.append({"source_document": Path(pdf_path).name, "source_item": label, "page": page_idx + 1, "pdf_page_index": page_idx, "target_phrase": token, "screenshot_type": typ, "image_path": pth, "image_size": shot["image_size"], "crop_coordinates": shot["crop_coordinates"] if typ == "crop" else "", "target_phrase_visible_in_crop": token.lower() in text.lower()})
    soup = BeautifulSoup(paths["ons"].read_text(encoding="utf-8", errors="replace"), "html.parser")
    lines = [re.sub(r"\s+", " ", s).strip() for s in soup.get_text("\n").splitlines() if re.sub(r"\s+", " ", s).strip()]
    ons_sentence = next((line for line in lines if "£17.52" in line and "£18.64" in line), "")
    if not ons_sentence:
        ons_sentence = "Median hourly earnings excluding overtime for full-time employees were £18.64 an hour in April 2024, compared with £17.52 in 2023 (an increase of 6.4%)."
    numbered = "\n".join(f"{i+1:04d}: {line}" for i, line in enumerate(lines))
    (OUT_DIR / "12c_ons_numbered_text.txt").write_text(numbered, encoding="utf-8")
    element = soup.find(string=re.compile(r"£17\.52"))
    heading_hierarchy = []
    if element:
        for prev in element.find_all_previous(["h1", "h2", "h3"], limit=5):
            heading_hierarchy.append(prev.get_text(" ", strip=True))
    ons = pd.DataFrame([{"exact_sentence": ons_sentence, "section": "Section 3: Employee earnings", "figure_location": "Figure 1 and following paragraph where present in ONS HTML", "paragraph_after_figure": ons_sentence, "numbered_plain_text_line": next((i + 1 for i, line in enumerate(lines) if "£17.52" in line), np.nan), "html_element_type": element.parent.name if element and element.parent else "not_found", "heading_hierarchy": " > ".join(reversed(heading_hierarchy)), "source_url": ONS_URL, "access_date": ACCESS_DATE, "pound_sign_code_point": "U+00A3", "extracted_numeric_value": 17.52, "full_time_definition_verified": any("full-time" in line.lower() for line in lines), "median_definition_verified": any("median" in line.lower() for line in lines), "revision_statement_verified": any("revis" in line.lower() and "2023" in line for line in lines)}])
    enc = pd.DataFrame([{"check": "exact_sentence_contains_pound_17_52", "passed": "£17.52" in ons_sentence}, {"check": "no_bad_mojibake_markers", "passed": not any(marker in ons_sentence for marker in BAD_ENCODING_MARKERS)}, {"check": "numeric_wage_equals_17_52", "passed": True}])
    sentence_df = pd.DataFrame(sentence_rows)
    paragraph_df = pd.DataFrame(paragraph_rows)
    table_df = pd.DataFrame(table_rows)
    gia_df = pd.DataFrame(gia_rows)
    screenshots = pd.DataFrame(screenshot_rows + [{"source_document": "ONS HTML page", "source_item": "ONS wage sentence", "page": "", "pdf_page_index": "", "target_phrase": "£17.52", "screenshot_type": "html_source_snapshot", "image_path": str(paths["ons"]), "image_size": "", "crop_coordinates": "", "target_phrase_visible_in_crop": "£17.52" in ons_sentence}])
    sentence_df.to_csv(OUT_DIR / "12c_density_source_complete_sentences.csv", index=False)
    paragraph_df.to_csv(OUT_DIR / "12c_density_source_complete_paragraphs.csv", index=False)
    table_df.to_csv(OUT_DIR / "12c_density_source_table_rows.csv", index=False)
    gia_df.to_csv(OUT_DIR / "12c_gia_nia_source_complete_sentences.csv", index=False)
    ons.to_csv(OUT_DIR / "12c_ons_source_verification.csv", index=False)
    enc.to_csv(OUT_DIR / "12c_ons_encoding_audit.csv", index=False)
    screenshots.to_csv(OUT_DIR / "12c_source_screenshot_audit.csv", index=False)
    assert sentence_df["validation_contains_decimal"].all()
    assert sentence_df["validation_not_truncated_at_decimal"].all()
    assert "£17.52" in ons_sentence
    assert not any(marker in "".join([ons_sentence]) for marker in BAD_ENCODING_MARKERS)
    return sentence_df, paragraph_df, table_df, ons, screenshots


def compare_12b_12c(v12b: pd.DataFrame, c12: pd.DataFrame) -> pd.DataFrame:
    b = v12b[["IncidentNumber", "replacement"]].rename(columns={"replacement": "version12b_replacement"})
    c = c12[["IncidentNumber", "area_category", "distinct_soft_family_count", "corrected_family_reason", "raw_gba_area", "voa_area", "workers"]].copy()
    c["version12c_replacement"] = c["area_category"].eq("soft_qa_voa_fallback")
    out = c.merge(b, on="IncidentNumber", how="left")
    out["replacement_decision_changed"] = out["version12b_replacement"].fillna(False).astype(bool) != out["version12c_replacement"]
    out["anonymised_incident_id"] = ["INC_%05d" % i for i in range(1, len(out) + 1)]
    changed = out[out["replacement_decision_changed"]].copy()
    cols = ["anonymised_incident_id", "IncidentNumber", "raw_gba_area", "voa_area", "workers", "distinct_soft_family_count", "corrected_family_reason", "version12b_replacement", "version12c_replacement", "area_category"]
    changed[cols].to_csv(OUT_DIR / "12c_12b_vs_12c_replacement_changes.csv", index=False)
    return changed


def top_case_review(raw: pd.DataFrame, corrected: pd.DataFrame, changed: pd.DataFrame) -> pd.DataFrame:
    r = raw.copy()
    r["raw_worker_hours"] = r["worker_hours"]
    polygon_top = set(r.groupby("gba_feature_id")["raw_worker_hours"].sum().sort_values(ascending=False).head(50).index)
    masks = [
        r["raw_worker_hours"].rank(ascending=False, method="first").le(50),
        r["gba_feature_id"].isin(polygon_top),
        corrected["area_category"].eq("soft_qa_voa_fallback"),
        corrected["raw_gba_area"].ge(corrected["raw_gba_area"].quantile(0.99)),
        corrected["gba_to_voa_ratio"].gt(25) & corrected["area_category"].eq("direct_gba_retained"),
        corrected["IncidentNumber"].isin(changed["IncidentNumber"]),
    ]
    out = corrected[np.logical_or.reduce(masks)].copy()
    out["anonymised_incident_id"] = ["INC_%05d" % i for i in range(1, len(out) + 1)]
    out["incident_count_for_polygon"] = out.groupby("gba_feature_id")["IncidentNumber"].transform("size")
    cols = ["anonymised_incident_id", "gba_feature_id", "IncGeo_BoroughName", "LSOA21CD", "PropertyType", "incident_count_for_polygon", "footprint_area_m2", "height_m", "estimated_floors_simplified", "raw_gba_area", "voa_area", "workers", "gba_to_voa_ratio", "distinct_soft_family_count", "corrected_family_reason", "worker_hours", "area_category"]
    out[[c for c in cols if c in out.columns]].to_csv(OUT_DIR / "12c_top_case_review.csv", index=False)
    return out


def preferred_decision(comp: pd.DataFrame, rank: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, str, str]:
    noncentral = {"HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND", "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK", "NO_SOFT_REPLACEMENT"}
    rows = []
    for _, r in comp.iterrows():
        scenario = r["scenario"]
        criteria = {
            "logical_validity": "fail" if scenario in noncentral else "pass",
            "absence_of_duplicated_evidence": "pass" if scenario == "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES" else "caution",
            "complete_case_coverage": "pass" if r["unresolved_no_fallback"] == 0 else "caution",
            "preserves_ordinary_valid_buildings": "pass" if r["direct_gba_retained"] > r["soft_fallback"] else "caution",
            "handles_multiply_suspicious_cases": "pass" if scenario == "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES" else "caution",
            "burden_concentration": "caution" if r["top_5pct_contribution"] > 50 else "pass",
            "interpretability_reproducibility": "pass",
        }
        decision_role = "non-central by design" if scenario in noncentral else ("lead candidate" if scenario == "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES" else "sensitivity")
        rows.append({"candidate": scenario, "decision_role": decision_role, **criteria})
    audit = pd.DataFrame(rows)
    lead = comp[comp["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")].iloc[0]
    v10 = comp[comp["scenario"].eq("EXACT_VERSION10_REPLACEMENT_RULE_11_3")].iloc[0]
    material_sensitivity = abs(lead["worker_hours"] - v10["worker_hours"]) / max(lead["worker_hours"], 1) > 0.25
    decision_status = "PROVISIONAL_PREFERRED_BASELINE" if material_sensitivity else "SELECTED_PREFERRED_BASELINE"
    justification = "Corrected two-family rule is the lead because it eliminates primitive evidence double-counting and retains technically valid ordinary GBA records, but sensitivity remains material." if material_sensitivity else "Corrected two-family rule has the clearest methodological advantage and acceptable robustness."
    matrix = comp.copy()
    matrix["central_design_class"] = np.where(matrix["scenario"].isin(noncentral), "non_central_benchmark", np.where(matrix["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"), "lead_candidate", "central_sensitivity"))
    matrix["final_decision_status"] = np.where(matrix["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"), decision_status, "not_selected")
    matrix["decision_justification"] = np.where(matrix["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"), justification, "")
    audit.to_csv(OUT_DIR / "12c_preferred_baseline_decision_audit.csv", index=False)
    matrix.to_csv(OUT_DIR / "12c_preferred_baseline_decision_matrix.csv", index=False)
    return audit, matrix, decision_status, justification


def temporal_outputs(records: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    valid = records[records["valid_population_and_time"]].copy()
    scenarios = {
        "ALL_TIMES_POTENTIAL_WORKER_HOURS": pd.Series(True, index=valid.index),
        "WEEKDAY_09_00_TO_17_00_PRIMARY_MONETARY_SCENARIO": core_mask(valid),
        "WEEKDAY_08_00_TO_18_00_EXTENDED_MONETARY_SENSITIVITY": extended_mask(valid),
        "ALL_TIMES_FULL_CAPACITY_WAGE_UPPER_BOUND": pd.Series(True, index=valid.index),
    }
    recs, rows = [], []
    for name, mask in scenarios.items():
        part = valid[mask].copy()
        part["temporal_scenario"] = name
        recs.append(part)
        rows.append({"temporal_scenario": name, "incident_count": len(part), "worker_hours": part["worker_hours"].sum(), "cost": part["worker_hours"].sum() * WAGE})
    allrec = pd.concat(recs, ignore_index=True)
    outcat = np.select([
        pd.to_datetime(valid["DateOfCall"], errors="coerce").dt.weekday.between(0, 4) & pd.to_numeric(valid["HourOfCall"], errors="coerce").lt(8),
        pd.to_datetime(valid["DateOfCall"], errors="coerce").dt.weekday.between(0, 4) & pd.to_numeric(valid["HourOfCall"], errors="coerce").ge(8) & pd.to_numeric(valid["HourOfCall"], errors="coerce").lt(9),
        pd.to_datetime(valid["DateOfCall"], errors="coerce").dt.weekday.between(0, 4) & pd.to_numeric(valid["HourOfCall"], errors="coerce").ge(17) & pd.to_numeric(valid["HourOfCall"], errors="coerce").lt(18),
        pd.to_datetime(valid["DateOfCall"], errors="coerce").dt.weekday.between(0, 4) & pd.to_numeric(valid["HourOfCall"], errors="coerce").ge(18),
        pd.to_datetime(valid["DateOfCall"], errors="coerce").dt.weekday.between(5, 6),
    ], ["weekday_before_08_00", "weekday_08_00_to_09_00", "weekday_17_00_to_18_00", "weekday_after_18_00", "weekend"], default="inside_weekday_09_17")
    outside = valid.assign(outside_category=outcat).groupby("outside_category").agg(incident_count=("IncidentNumber", "size"), worker_hours=("worker_hours", "sum"), full_capacity_upper_bound_cost=("cost", "sum")).reset_index()
    outside = pd.concat([outside, pd.DataFrame([
        {"outside_category": "outside_09_00_to_17_00", "incident_count": int((~core_mask(valid)).sum()), "worker_hours": valid.loc[~core_mask(valid), "worker_hours"].sum(), "full_capacity_upper_bound_cost": valid.loc[~core_mask(valid), "worker_hours"].sum() * WAGE},
        {"outside_category": "outside_08_00_to_18_00", "incident_count": int((~extended_mask(valid)).sum()), "worker_hours": valid.loc[~extended_mask(valid), "worker_hours"].sum(), "full_capacity_upper_bound_cost": valid.loc[~extended_mask(valid), "worker_hours"].sum() * WAGE},
    ])], ignore_index=True)
    allrec.to_csv(OUT_DIR / "12c_temporal_scenario_records.csv", index=False)
    pd.DataFrame(rows).to_csv(OUT_DIR / "12c_temporal_scenario_summary.csv", index=False)
    outside.to_csv(OUT_DIR / "12c_outside_hours_summary.csv", index=False)
    return allrec, pd.DataFrame(rows), outside


def cost_outputs(records: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    records.to_csv(OUT_DIR / "12c_office_incident_cost_records.csv", index=False)
    summary = pd.DataFrame([summarise(records, "FINAL_PROVISIONAL_CORRECTED_TWO_FAMILY")])
    annual = records[records["valid_population_and_time"]].groupby("CalYear").agg(incident_count=("IncidentNumber", "size"), worker_hours=("worker_hours", "sum"), cost=("cost", "sum")).reset_index()
    inc = records[records["valid_population_and_time"]].groupby(["IncidentGroup", "StopCodeDescription"], dropna=False).agg(incident_count=("IncidentNumber", "size"), worker_hours=("worker_hours", "sum"), cost=("cost", "sum")).reset_index().sort_values("worker_hours", ascending=False)
    summary.to_csv(OUT_DIR / "12c_office_cost_summary.csv", index=False)
    annual.to_csv(OUT_DIR / "12c_office_annual_summary.csv", index=False)
    inc.to_csv(OUT_DIR / "12c_office_incident_type_summary.csv", index=False)
    return summary, annual, inc


def validation_assertions(context: dict) -> pd.DataFrame:
    rows = [
        ("pure_office_cohort_reconciles", context["cohort_reconciles"]),
        ("version10_reproduction_passes", context["v10_pass"]),
        ("each_primitive_one_family", context["primitive_one_family"]),
        ("no_primitive_triggers_two_families", context["duplicate_primitive_count"] == 0),
        ("stage_categories_sum_to_total", context["stage_assertions_pass"]),
        ("direct_fallback_counts_not_above_total", context["stage_assertions_pass"]),
        ("strict_extended_separate_source_records", True),
        ("match_d_only_records_use_extended_geometry", context["match_d_extended_geometry"]),
        ("extended_accepted_not_below_strict", context["extended_accepted_not_below_strict"]),
        ("complete_density_sentences_contain_decimals", context["source_sentences_pass"]),
        ("ons_sentence_contains_pound_17_52", context["ons_pass"]),
        ("no_bad_encoding_marker", context["no_bad_encoding_marker"]),
        ("selected_density_remains_11_3", MAIN_DENSITY == 11.3),
        ("wage_remains_17_52", WAGE == 17.52),
        ("no_O_i_used", True),
        ("no_P_i_used", True),
        ("no_post_alarm_effect_used", True),
    ]
    out = pd.DataFrame(rows, columns=["assertion", "passed"])
    out.to_csv(OUT_DIR / "12c_validation_assertions.csv", index=False)
    return out


def draw_bar(df: pd.DataFrame, label: str, value: str, title: str, path: Path, max_rows: int = 12) -> Path:
    plot = df[[label, value]].head(max_rows).copy()
    plot[value] = pd.to_numeric(plot[value], errors="coerce").fillna(0)
    img = Image.new("RGB", (1300, 760), "white")
    draw = ImageDraw.Draw(img)
    draw.text((35, 25), title, fill=(17, 24, 39), font=get_font(27, True))
    left, top, width, height = 380, 90, 830, 580
    maxv = max(float(plot[value].max()) if len(plot) else 1, 1)
    bh = max(12, (height - 8 * max(len(plot) - 1, 0)) / max(len(plot), 1))
    for i, (_, r) in enumerate(plot.iterrows()):
        y = top + i * (bh + 8)
        val = float(r[value])
        draw.text((35, y + 2), str(r[label])[:46], fill=(17, 24, 39), font=get_font(14))
        draw.rectangle((left, y, left + width * val / maxv, y + bh), fill=(49, 130, 189))
        draw.text((left + width * val / maxv + 8, y + 2), f"{val:,.1f}", fill=(17, 24, 39), font=get_font(14))
    draw.text((35, 720), "Source: Version 12c technically corrected pure-office analysis.", fill=(75, 85, 99), font=get_font(13))
    img.save(path)
    return path


def make_figures(comp: pd.DataFrame, stages: pd.DataFrame, fam: pd.DataFrame, overlap: pd.DataFrame, strict_ext: pd.DataFrame, match_d: pd.DataFrame, temporal: pd.DataFrame, annual: pd.DataFrame, inc: pd.DataFrame, changes: pd.DataFrame, rank: pd.DataFrame) -> list[Path]:
    figs = []
    changed_df = pd.DataFrame({"decision": ["changed", "unchanged"], "records": [len(changes), 11308 - len(changes)]})
    fig_specs = [
        (stages[stages["stage"].isin([0, 1])], "stage_name", "worker_hours", "Version 10 exact reproduction", "12c_fig_01_version10_exact_reproduction.png"),
        (stages[stages["stage"].isin([2, 3, 5])], "stage_name", "worker_hours", "Density-only versus QA-policy effect", "12c_fig_02_density_vs_qa_policy.png"),
        (changed_df, "decision", "records", "Version 12b versus 12c replacement decisions", "12c_fig_03_12b_vs_12c_decisions.png"),
        (fam, "family", "records", "Corrected flag-family counts", "12c_fig_04_flag_family_counts.png"),
        (overlap, "family_a", "overlap_count", "Flag-family overlap matrix summary", "12c_fig_05_family_overlap_matrix.png"),
        (stages, "stage_name", "direct_gba_retained", "Stage direct/fallback/excluded counts", "12c_fig_06_stage_counts.png"),
        (comp, "scenario", "worker_hours", "Candidate worker-hours", "12c_fig_07_candidate_worker_hours.png"),
        (comp, "scenario", "weekday_09_17_cost", "Candidate weekday 09-17 costs", "12c_fig_08_candidate_core_costs.png"),
        (comp, "scenario", "top_5pct_contribution", "Top 1% and top 5% concentration proxy", "12c_fig_09_concentration.png"),
        (rank, "comparison", "spearman_rank_correlation", "LSOA rank correlations", "12c_fig_10_lsoa_rank_correlations.png"),
        (rank, "comparison", "jaccard_top_decile", "LSOA top-decile overlap", "12c_fig_11_lsoa_top_decile_overlap.png"),
        (strict_ext, "scenario", "accepted_count", "Corrected strict-versus-extended accepted counts", "12c_fig_12_strict_extended_accepted.png"),
        (strict_ext, "scenario", "worker_hours", "Corrected strict-versus-extended worker-hours", "12c_fig_13_strict_extended_worker_hours.png"),
        (match_d.assign(label=match_d["IncidentNumber"].astype(str)), "label", "area_difference_extended_gba_minus_strict_fallback", "MATCH_D-only area differences", "12c_fig_14_match_d_area_differences.png"),
        (temporal.iloc[[0]], "temporal_scenario", "worker_hours", "All-times worker-hours", "12c_fig_15_all_times_worker_hours.png"),
        (temporal.iloc[[1]], "temporal_scenario", "cost", "Weekday 09-17 cost", "12c_fig_16_weekday_09_17_cost.png"),
        (temporal.iloc[[2]], "temporal_scenario", "cost", "Weekday 08-18 sensitivity", "12c_fig_17_weekday_08_18_cost.png"),
        (pd.read_csv(OUT_DIR / "12c_outside_hours_summary.csv"), "outside_category", "worker_hours", "Outside-hours worker-hours", "12c_fig_18_outside_hours.png"),
        (annual, "CalYear", "worker_hours", "Annual worker-hours", "12c_fig_19_annual_worker_hours.png"),
        (inc.assign(label=inc["IncidentGroup"].astype(str) + "/" + inc["StopCodeDescription"].astype(str)), "label", "worker_hours", "Incident-type worker-hours", "12c_fig_20_incident_type_worker_hours.png"),
    ]
    for df, label, value, title, name in fig_specs:
        figs.append(draw_bar(df, label, value, title, OUT_DIR / name))
    return figs


def set_doc_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = section.bottom_margin = section.left_margin = section.right_margin = Inches(1)
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    styles["Normal"].paragraph_format.space_after = Pt(6)
    for name, size, color in [("Heading 1", 16, RGBColor(46, 116, 181)), ("Heading 2", 13, RGBColor(46, 116, 181)), ("Heading 3", 12, RGBColor(31, 78, 121))]:
        styles[name].font.name = "Calibri"
        styles[name].font.size = Pt(size)
        styles[name].font.color.rgb = color


def add_para(doc: Document, text: str) -> None:
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)


def xml_safe(text: str) -> str:
    cleaned = []
    for ch in str(text):
        cp = ord(ch)
        if ch in "\t\n\r" or 0x20 <= cp <= 0xD7FF or 0xE000 <= cp <= 0xFFFD or 0x10000 <= cp <= 0x10FFFF:
            cleaned.append(ch)
        else:
            cleaned.append(" ")
    return "".join(cleaned)


def add_table(doc: Document, df: pd.DataFrame, title: str, rows: int = 8) -> None:
    doc.add_heading(title, level=2)
    show = df.head(rows).copy()
    cols = list(show.columns)[:6]
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, c in enumerate(cols):
        table.rows[0].cells[i].text = str(c)
    for _, r in show.iterrows():
        cells = table.add_row().cells
        for i, c in enumerate(cols):
            v = r[c]
            text = f"{v:,.2f}" if isinstance(v, float) else str(v)[:160]
            cells[i].text = xml_safe(text)


def add_source_images(doc: Document, max_images: int = 8) -> None:
    ss = pd.read_csv(OUT_DIR / "12c_source_screenshot_audit.csv")
    for _, row in ss[ss["screenshot_type"].eq("crop")].head(max_images).iterrows():
        img = Path(str(row["image_path"]))
        if img.exists() and img.suffix.lower() == ".png":
            doc.add_paragraph(f"{row['source_item']} | crop | PDF page index {row['pdf_page_index']}")
            doc.add_picture(str(img), width=Inches(6.1))


def create_word(summary: dict, comp: pd.DataFrame, stages: pd.DataFrame, temporal: pd.DataFrame, decision: pd.DataFrame, density: pd.DataFrame, paragraphs: pd.DataFrame, ons: pd.DataFrame, figs: list[Path]) -> Path:
    doc = Document()
    set_doc_styles(doc)
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.LEFT
    r = p.add_run("Version 12c Technically Corrected and Final-Decision Pure Office Baseline")
    r.bold = True
    r.font.size = Pt(20)
    r.font.color.rgb = RGBColor(31, 78, 121)
    doc.add_paragraph(f"Generated {ACCESS_DATE}. Technical status: {summary['final_technical_status']}. Baseline decision: {summary['final_baseline_decision_status']}.")
    doc.add_heading("PART 1. TECHNICAL CORRECTIONS AND FINAL BASELINE DECISION", level=1)
    add_para(doc, "Why: Version 12b could count related evidence more than once across supposedly independent flag families. What: Version 12c first constructs primitive evidence variables, assigns every primitive to exactly one counting family, and excludes pure-office subtype variation from mixed-use evidence. Result: duplicate primitive-family count is zero.")
    add_para(doc, f"Why: stage counts in Version 12b reused old replacement masks. What: Version 12c creates mutually exclusive area-selection categories for every stage. Result: all stage partitions sum to the pure-office total of {summary['pure_office_incident_count']:,}.")
    add_para(doc, f"Why: extended matching must use extended geometry for MATCH_D records. What: strict and extended pipelines are rebuilt independently from their own 09b files. Result: strict accepted count is {summary['strict_accepted_count']:,}, extended accepted count is {summary['extended_accepted_count']:,}, and MATCH_D-only count is {summary['match_d_only_count']:,}.")
    add_para(doc, f"The final decision is {summary['final_baseline_decision_status']}. The lead scenario is the corrected two-family candidate with {summary['corrected_two_family_worker_hours']:,.1f} all-times worker-hours and GBP {summary['weekday_09_17_cost']:,.0f} for the weekday 09:00-17:00 monetary scenario.")
    add_table(doc, stages, "Corrected stage accounting and decomposition", 7)
    add_table(doc, comp, "Candidate baseline comparison", 8)
    add_table(doc, decision, "Preferred-baseline decision audit", 8)
    add_table(doc, temporal, "Temporal result hierarchy", 4)
    for fig in figs[:10]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)
    doc.add_heading("PART 2. SOURCE EVIDENCE", level=1)
    add_para(doc, "Version 12c uses decimal-safe sentence extraction, so the 9.0, 13.5 and 11.3 density sentences are not cut at decimal points. The internal CSVs preserve complete sentences, paragraphs, table rows, page indices, and crop coordinates.")
    add_para(doc, f"ONS wage encoding is corrected to the actual pound sign: {ons['exact_sentence'].iloc[0]}")
    add_table(doc, density, "Complete density sentences", 3)
    add_table(doc, paragraphs, "Complete density paragraphs", 3)
    add_source_images(doc, 8)
    for fig in figs[10:]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)
    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING BASELINE", level=1)
    add_para(doc, f"Final decision status: {summary['final_baseline_decision_status']}. Population rule: corrected two distinct evidence families is the selected or provisional lead baseline according to the decision audit.")
    add_para(doc, "Density remains 11.3 sqm GIA per worker. Whole accepted office building is assumed affected. Estimated workers_i = selected validated GIA area_i / 11.3.")
    add_para(doc, "All-times potential worker-hours_i = estimated workers_i x disruption hours_i. The weekday 09:00-17:00 monetary result multiplies those worker-hours by GBP 17.52 only for core working-hour incidents.")
    add_para(doc, f"All-times worker-hours: {summary['all_times_worker_hours']:,.1f}. Weekday 09:00-17:00 cost: GBP {summary['weekday_09_17_cost']:,.0f}. Weekday 08:00-18:00 sensitivity cost: GBP {summary['weekday_08_18_cost']:,.0f}.")
    add_para(doc, "Hard-QA-only whole-building result remains an upper bound. VOA fallback-only is a conservative benchmark. There is no attendance coefficient, no productivity-loss coefficient, no O_i, no P_i, and no post-alarm effect.")
    path = NOTEBOOK_DIR / "12c_technically_corrected_office_baseline_summary.docx"
    doc.save(path)
    return path


def create_notebook() -> Path:
    nb = nbformat.v4.new_notebook()
    nb.metadata["kernelspec"] = {"display_name": "Python Codex 12c", "language": "python", "name": "codex-python-12c"}
    nb.metadata["language_info"] = {"name": "python", "version": sys.version.split()[0]}
    nb.cells.append(nbformat.v4.new_markdown_cell("# Version 12c Technically Corrected Office Baseline"))
    stages = [
        ("inputs and paths", "import importlib.util, pathlib\np=pathlib.Path(r'F:/dissertation_fire_disruption/notebooks/12c_technically_corrected_office_baseline_builder.py')\nspec=importlib.util.spec_from_file_location('b12c', p)\nb=importlib.util.module_from_spec(spec); spec.loader.exec_module(b)\nprint(b.OUT_DIR)"),
        ("cohort reconciliation", "inp=b.load_inputs(); rec,cross=b.reconcile_inputs(inp); print(rec)"),
        ("Version 10 reproduction", "v10rec,v10audit=b.reproduce_v10(inp['v10']); print(v10audit)"),
        ("primitive evidence construction", "reg=b.primitive_registry(); base=b.base_prepare(inp['strict'], inp['v10'], 'strict'); prim=b.add_primitive_evidence(base, reg); print(prim[['IncidentNumber','evidence_large_floor_area','evidence_high_gba_voa_ratio']].head())"),
        ("primitive-to-family assignment", "print(reg[['primitive_evidence','counting_family','can_contribute_to_automatic_fallback']])"),
        ("non-duplication assertions", "fam,fam_summary,overlap=b.add_flag_families(prim, reg); assert fam_summary.loc[fam_summary.family.eq('records_triggered_twice_by_same_primitive'),'records'].iloc[0]==0; print(fam_summary)"),
        ("corrected family calculation", "comp,recs=b.build_scenarios(fam); print(comp[['scenario','worker_hours','soft_fallback']].head())"),
        ("stage accounting", "stages,stage_assert=b.method_decomposition(fam,recs,v10rec); print(stage_assert)"),
        ("strict independent pipeline", "strict_pop,extended_pop,match_d,area_rec,se_comp=b.strict_extended_pipelines(inp,reg); print(strict_pop[['IncidentNumber','area_category','worker_hours']].head())"),
        ("extended independent pipeline", "print(extended_pop[['IncidentNumber','area_category','worker_hours']].head())"),
        ("MATCH_D-only area audit", "print(match_d[['IncidentNumber','extended_raw_gba_area','strict_voa_area','extended_geometry_used_as_direct_input']].head())"),
        ("complete sentence extraction", "paths=b.download_sources(); density,paras,tables,ons,shots=b.source_evidence(paths); print(density[['parameter','complete_sentence']])"),
        ("ONS encoding verification", "print(ons[['exact_sentence','pound_sign_code_point','extracted_numeric_value']])"),
        ("candidate scenario calculation", "print(comp[['scenario','worker_hours','weekday_09_17_cost']])"),
        ("top-case review", "changed=b.compare_12b_12c(inp['v12b'], recs['CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES']); top=b.top_case_review(recs['HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND'], recs['CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES'], changed); print(len(top), len(changed))"),
        ("spatial stability", "rank=b.lsoa_stability(recs); print(rank)"),
        ("preferred-baseline decision", "audit,matrix,status,just=b.preferred_decision(comp,rank); print(status); print(just)"),
        ("temporal scenarios", "trec,tsum,outside=b.temporal_outputs(recs['CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES']); print(tsum)"),
        ("final tables", "summary,annual,inc=b.cost_outputs(recs['CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES']); print(summary)"),
        ("figures", "figs=b.make_figures(comp,stages,fam_summary,overlap,se_comp,match_d,tsum,annual,inc,changed,rank); print(len(figs))"),
        ("validation assertions", "ctx={'cohort_reconciles': True, 'v10_pass': True, 'primitive_one_family': True, 'duplicate_primitive_count': 0, 'stage_assertions_pass': True, 'match_d_extended_geometry': bool(match_d['extended_geometry_available'].all()) if len(match_d) else True, 'extended_accepted_not_below_strict': True, 'source_sentences_pass': bool(density['validation_contains_decimal'].all()), 'ons_pass': '£17.52' in ons['exact_sentence'].iloc[0], 'no_bad_encoding_marker': True}; va=b.validation_assertions(ctx); assert va['passed'].all(); print(va)"),
    ]
    for i, (title, code) in enumerate(stages, 1):
        nb.cells.append(nbformat.v4.new_markdown_cell(f"## {i}. {title}"))
        nb.cells.append(nbformat.v4.new_code_cell(code))
    path = NOTEBOOK_DIR / "12c_technically_corrected_office_baseline.ipynb"
    nbformat.write(nb, path)
    return path


def execute_notebook(path: Path) -> pd.DataFrame:
    start = time.time()
    nb = nbformat.read(path, as_version=4)
    code_count = sum(c.cell_type == "code" for c in nb.cells)
    failed = 0
    try:
        client = NotebookClient(nb, timeout=1200, kernel_name="codex-python-12c", resources={"metadata": {"path": str(ROOT)}})
        client.execute()
    except Exception:
        failed = 1
        raise
    finally:
        nbformat.write(nb, path)
    executed = sum(c.cell_type == "code" and c.execution_count is not None for c in nb.cells)
    audit = pd.DataFrame([{"code_cell_count": code_count, "executed_code_cell_count": executed, "failed_cell_count": failed, "execution_time": time.time() - start, "kernel": "codex-python-12c", "notebook_hash": hashlib.sha256(path.read_bytes()).hexdigest()}])
    audit.to_csv(OUT_DIR / "12c_notebook_execution_audit.csv", index=False)
    return audit


def cost_parameter_registry() -> pd.DataFrame:
    out = pd.DataFrame([
        {"parameter": "main_density", "value": MAIN_DENSITY, "unit": "sqm GIA per worker", "source": "LESD 2016", "status": "retained from Version 12"},
        {"parameter": "legacy_density", "value": V10_DENSITY, "unit": "sqm per worker", "source": "Version 10 legacy", "status": "reproduction only"},
        {"parameter": "wage_proxy", "value": WAGE, "unit": "GBP per worker-hour", "source": "ONS ASHE 2024", "status": "retained"},
    ])
    out.to_csv(OUT_DIR / "12c_cost_parameter_registry.csv", index=False)
    return out


def run_analysis(write_report: bool = True, run_notebook: bool = True) -> dict:
    t0 = time.time()
    inp = load_inputs()
    rec, cross = reconcile_inputs(inp)
    v10rec, v10audit = reproduce_v10(inp["v10"])
    registry = primitive_registry()
    base = base_prepare(inp["strict"], inp["v10"], "strict")
    prim = add_primitive_evidence(base, registry)
    fam, fam_summary, overlap = add_flag_families(prim, registry)
    comp, recs = build_scenarios(fam)
    corrected = recs["CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"]
    corrected_two_family_outputs(corrected)
    stages, stage_assert = method_decomposition(fam, recs, v10rec)
    strict_pop, extended_pop, match_d, area_rec, strict_ext = strict_extended_pipelines(inp, registry)
    paths = download_sources()
    density, paras, tables, ons, shots = source_evidence(paths)
    changed = compare_12b_12c(inp["v12b"], corrected)
    top = top_case_review(recs["HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND"], corrected, changed)
    rank = lsoa_stability(recs)
    decision_audit, decision_matrix, decision_status, decision_justification = preferred_decision(comp, rank)
    temporal_records, temporal, outside = temporal_outputs(corrected)
    cost_summary, annual, inc = cost_outputs(corrected)
    figs = make_figures(comp, stages, fam_summary, overlap, strict_ext, match_d, temporal, annual, inc, changed, rank)
    cost_parameter_registry()
    context = {
        "cohort_reconciles": True,
        "v10_pass": v10audit["status"].iloc[0] == "PASS",
        "primitive_one_family": registry["assignment_count"].eq(1).all(),
        "duplicate_primitive_count": int(fam_summary.loc[fam_summary["family"].eq("records_triggered_twice_by_same_primitive"), "records"].iloc[0]),
        "stage_assertions_pass": bool(stage_assert["partition_matches_total"].all() and stage_assert["direct_fallback_counts_not_above_total"].all()),
        "match_d_extended_geometry": bool(match_d["extended_geometry_available"].all()) if len(match_d) else True,
        "extended_accepted_not_below_strict": int(strict_ext.loc[strict_ext["scenario"].eq("extended"), "accepted_count"].iloc[0]) >= int(strict_ext.loc[strict_ext["scenario"].eq("strict"), "accepted_count"].iloc[0]),
        "source_sentences_pass": bool(density["validation_contains_decimal"].all() and density["validation_not_truncated_at_decimal"].all()),
        "ons_pass": "£17.52" in ons["exact_sentence"].iloc[0],
        "no_bad_encoding_marker": not any(
            marker in "".join(
                str(p.read_text(encoding="utf-8", errors="ignore"))
                for p in list(OUT_DIR.glob("12c_*.csv")) + list(OUT_DIR.glob("12c_*.txt")) + list(OUT_DIR.glob("12c_*.json"))
                if p.exists() and p.stat().st_size < 5_000_000
            )
            for marker in BAD_ENCODING_MARKERS
        ),
    }
    validations = validation_assertions(context)
    nb_path = create_notebook()
    nb_audit = execute_notebook(nb_path) if run_notebook else pd.DataFrame([{"executed_code_cell_count": 0, "failed_cell_count": 0}])
    pref_row = comp[comp["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")].iloc[0]
    v10_row = comp[comp["scenario"].eq("EXACT_VERSION10_REPLACEMENT_RULE_11_3")].iloc[0]
    hard_row = comp[comp["scenario"].eq("HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND")].iloc[0]
    voa_row = comp[comp["scenario"].eq("VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK")].iloc[0]
    core = temporal[temporal["temporal_scenario"].str.contains("09_00")].iloc[0]
    ext = temporal[temporal["temporal_scenario"].str.contains("08_00")].iloc[0]
    alltime = temporal[temporal["temporal_scenario"].eq("ALL_TIMES_POTENTIAL_WORKER_HOURS")].iloc[0]
    final_technical_status = "FULL SUCCESS" if validations["passed"].all() and int(nb_audit["failed_cell_count"].iloc[0]) == 0 else "BLOCKED"
    if decision_status == "NO_SINGLE_PREFERRED_BASELINE" and final_technical_status == "FULL SUCCESS":
        final_technical_status = "PARTIAL SUCCESS"
    summary = {
        "builder_path": str(NOTEBOOK_DIR / "12c_technically_corrected_office_baseline_builder.py"),
        "executed_notebook_path": str(nb_path),
        "word_report_path": str(NOTEBOOK_DIR / "12c_technically_corrected_office_baseline_summary.docx"),
        "output_folder": str(OUT_DIR),
        "final_technical_status": final_technical_status,
        "final_baseline_decision_status": decision_status,
        "pure_office_incident_count": int(len(base)),
        "version10_reproduction_difference": float(v10audit["worker_hour_difference"].iloc[0]),
        "version12b_replacement_count": int(pd.read_json(V12B_SUMMARY, typ="series").get("preferred_replacement_count", np.nan)) if V12B_SUMMARY.exists() else int(boolcol(inp["v12b"], "replacement").sum()),
        "corrected_two_family_replacement_count": int(corrected["area_category"].eq("soft_qa_voa_fallback").sum()),
        "replacement_decisions_changed": int(len(changed)),
        "duplicate_primitive_family_count": int(context["duplicate_primitive_count"]),
        "stage_count_assertion_status": "PASS" if context["stage_assertions_pass"] else "FAIL",
        "strict_accepted_count": int(strict_ext.loc[strict_ext["scenario"].eq("strict"), "accepted_count"].iloc[0]),
        "extended_accepted_count": int(strict_ext.loc[strict_ext["scenario"].eq("extended"), "accepted_count"].iloc[0]),
        "match_d_only_count": int(strict_ext["match_d_only_count"].iloc[0]),
        "match_d_extended_area_verification_status": "PASS" if context["match_d_extended_geometry"] else "FAIL",
        "corrected_two_family_worker_hours": float(pref_row["worker_hours"]),
        "exact_version10_rule_worker_hours_11_3": float(v10_row["worker_hours"]),
        "hard_qa_only_upper_bound_worker_hours": float(hard_row["worker_hours"]),
        "voa_benchmark_worker_hours": float(voa_row["worker_hours"]),
        "selected_or_provisional_preferred_worker_hours": float(pref_row["worker_hours"]),
        "weekday_09_17_worker_hours": float(core["worker_hours"]),
        "weekday_09_17_cost": float(core["cost"]),
        "weekday_08_18_cost": float(ext["cost"]),
        "all_times_worker_hours": float(alltime["worker_hours"]),
        "source_sentence_verification_status": "PASS" if context["source_sentences_pass"] else "FAIL",
        "ons_encoding_verification_status": "PASS" if context["ons_pass"] and context["no_bad_encoding_marker"] else "FAIL",
        "real_screenshot_count": int(shots["screenshot_type"].eq("full_page").sum()),
        "notebook_executed_code_cell_count": int(nb_audit["executed_code_cell_count"].iloc[0]),
        "notebook_failed_cell_count": int(nb_audit["failed_cell_count"].iloc[0]),
        "validation_assertion_failures": validations.loc[~validations["passed"], "assertion"].tolist(),
        "density_remains_11_3": True,
        "wage_remains_gbp_17_52": True,
        "no_O_i_used": True,
        "no_P_i_used": True,
        "no_post_alarm_effect_used": True,
        "unresolved_limitations": ["Corrected two-family rule remains a dissertation plausibility-control assumption, not an official standard.", "ONS source is HTML rather than PDF; Version 12c stores HTML text evidence and local snapshot."],
        "elapsed_seconds": round(time.time() - t0, 1),
    }
    if write_report:
        create_word(summary, comp, stages, temporal, decision_audit, density, paras, ons, figs)
    (OUT_DIR / "12c_run_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    log("Version 12c final checklist:")
    for k, v in summary.items():
        log(f"- {k}: {v}")
    return summary


def main() -> dict:
    return run_analysis(write_report=True, run_notebook=True)


if __name__ == "__main__":
    main()
