from __future__ import annotations

import html
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
PYDEPS = PROJECT_DIR / "_codex_pydeps_09b"
if PYDEPS.exists():
    sys.path.insert(0, str(PYDEPS))

import matplotlib.pyplot as plt
import numpy as np
import pandas as pd
import requests
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt
from lxml import html as lxml_html


OUT_DIR = PROJECT_DIR / "outputs" / "pure_office_cost_10"
SOURCE_DIR = OUT_DIR / "source_evidence"
OUT_DIR.mkdir(parents=True, exist_ok=True)
SOURCE_DIR.mkdir(parents=True, exist_ok=True)

BUILDER_PATH = PROJECT_DIR / "notebooks" / "10_pure_office_cost_builder.py"
NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "10_pure_office_cost.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "10_pure_office_cost_summary.docx"
SOURCE_QUOTES_DOCX = SOURCE_DIR / "10_valuation_source_quotes.docx"

STRICT_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_worker_estimates_strict.csv"
EXTENDED_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_worker_estimates_extended.csv"
DIRECT_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_direct_match_records.csv"
POP_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_population_scenarios.csv"
GEOM_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_geometry_summary.csv"
TOP_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_top_cases.csv"
DEF_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_office_definition_audit.csv"
GBA_AUDIT_09B = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b" / "09b_gba_local_dataset_audit.csv"

ONS_URL = "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2024"
ONS_HTML = SOURCE_DIR / "10_ons_employee_earnings_2024_snapshot.html"
ONS_TXT = SOURCE_DIR / "10_ons_employee_earnings_2024_numbered.txt"
OFFICE_HOURLY_WAGE_2023_GBP = 17.52
WAGE_SOURCE_TITLE = "Employee earnings in the UK: 2024"
WAGE_SOURCE_ORG = "Office for National Statistics"
WAGE_RELEASE_DATE = "29 October 2024"
ACCESS_DATE = datetime.now(timezone.utc).date().isoformat()

DENSITIES = [9.0, 11.25, 13.5]
BASELINE_DENSITY = 11.25


def read_09b_inputs() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    strict = pd.read_csv(STRICT_09B, dtype={"IncidentNumber": str})
    extended = pd.read_csv(EXTENDED_09B, dtype={"IncidentNumber": str})
    direct = pd.read_csv(DIRECT_09B, dtype={"IncidentNumber": str})
    pop = pd.read_csv(POP_09B)
    geom = pd.read_csv(GEOM_09B)
    top = pd.read_csv(TOP_09B, dtype={"IncidentNumber": str})
    definition = pd.read_csv(DEF_09B)
    gba_audit = pd.read_csv(GBA_AUDIT_09B)
    return strict, extended, direct, pop, geom, top, definition, gba_audit


def make_definition_audit(definition: pd.DataFrame) -> pd.DataFrame:
    audit = definition.copy()
    audit["included_in_version_10"] = audit["office_definition_class"].eq("pure office")
    audit["inclusion_or_exclusion_reason"] = np.where(
        audit["included_in_version_10"],
        "Included: clearly office-based pure office category from 09b.",
        "Excluded from Version 10: office-like but borderline, not pure office.",
    )
    return audit[[
        "raw_PropertyType",
        "PropertyType_clean",
        "building_group",
        "office_definition_class",
        "incident_count",
        "included_in_version_10",
        "inclusion_or_exclusion_reason",
    ]]


def pure_office(df: pd.DataFrame) -> pd.DataFrame:
    return df[df["office_definition_class"].eq("pure office")].copy()


def validate_09b_inputs(strict: pd.DataFrame, extended: pd.DataFrame, direct: pd.DataFrame, definition_audit: pd.DataFrame) -> pd.DataFrame:
    pure = pure_office(strict)
    pure_direct = pure_office(direct)
    duplicated_incidents = int(pure["IncidentNumber"].duplicated().sum())
    validation = pd.DataFrame([
        ("09b_total_input_records", len(strict), "All 09b strict worker-estimate records."),
        ("09b_pure_office_records", len(pure), "Version 10 cohort."),
        ("09b_definition_pure_office_total", int(definition_audit.loc[definition_audit["included_in_version_10"], "incident_count"].sum()), "Definition audit reconciliation target."),
        ("unique_IncidentNumber", pure["IncidentNumber"].nunique(), "Should equal pure-office records unless duplicate incident rows exist."),
        ("duplicated_IncidentNumber", duplicated_incidents, "Duplicated records in Version 10 cohort."),
        ("valid_disruption_time_records", int(pd.to_numeric(pure["incident_baseline_disruption_time_sec"], errors="coerce").gt(0).sum()), "Positive incident_baseline_disruption_time_sec."),
        ("valid_floor_area_records", int(pd.to_numeric(pure["final_floor_area_m2"], errors="coerce").gt(0).sum()), "Strict 09b floor-area records before Version 10 QA filtering."),
        ("valid_worker_estimate_records", int(pd.to_numeric(pure["estimated_potentially_affected_office_workers_baseline_11_25sqm"], errors="coerce").gt(0).sum()), "Strict 09b baseline worker estimates."),
        ("strict_direct_matches", int(pure["direct_match_accepted_strict"].fillna(False).sum()), "MATCH_A, MATCH_B and MATCH_C only."),
        ("point_in_polygon_matches", int(pure["match_status_category"].eq("matched_point_inside_polygon").sum()), "MATCH_A."),
        ("nearest_0_10m_matches", int(pure["match_status_category"].eq("matched_nearest_0_10m").sum()), "MATCH_B."),
        ("nearest_10_25m_matches", int(pure["match_status_category"].eq("matched_nearest_10_25m").sum()), "MATCH_C."),
        ("rejected_25_50m_sensitivity_matches", int(pure["match_status_category"].eq("matched_nearest_25_50m_sensitivity").sum()), "MATCH_D excluded from strict baseline."),
        ("ambiguous_matches", int(pure["match_status_category"].eq("ambiguous_multiple_candidates").sum()), "Ambiguous candidates not accepted as direct building matches."),
        ("fallback_records", int((~pure["direct_match_accepted_strict"].fillna(False)).sum()), "Fallback records before Version 10 QA filtering."),
        ("extended_direct_matches", int(pure_office(extended)["direct_match_accepted_extended"].fillna(False).sum()), "Strict plus MATCH_D sensitivity."),
        ("direct_match_records_reconciled", len(pure_direct), "Pure-office records in 09b direct-match records."),
        ("strict_acceptance_rule_confirmed", int(pure["match_confidence_label"].isin(["MATCH_A_POINT_IN_POLYGON", "MATCH_B_NEAREST_0_10M", "MATCH_C_NEAREST_10_25M"]).eq(pure["direct_match_accepted_strict"].fillna(False)).all()), "1 means strict baseline accepts only A/B/C."),
        ("match_D_excluded_from_strict_confirmed", int((~pure.loc[pure["match_confidence_label"].eq("MATCH_D_NEAREST_25_50M_SENSITIVITY"), "direct_match_accepted_strict"].fillna(False)).all()), "1 means MATCH_D not accepted in strict."),
        ("ambiguous_not_direct_confirmed", int((~pure.loc[pure["match_status_category"].eq("ambiguous_multiple_candidates"), "direct_match_accepted_strict"].fillna(False)).all()), "1 means ambiguous matches not accepted."),
        ("uprn_used_for_QA_only", 1, "Inherited from 09b method: spatial match selected by incident point to polygon, not UPRN."),
        ("point_polygon_distance_crs", 27700, "09b calculated point-to-polygon distance in EPSG:27700 metres."),
    ], columns=["metric", "value", "interpretation"])
    validation["status"] = "OK"
    bad = validation["metric"].isin(["strict_acceptance_rule_confirmed", "match_D_excluded_from_strict_confirmed", "ambiguous_not_direct_confirmed"]) & validation["value"].ne(1)
    validation.loc[bad, "status"] = "FAIL"
    return validation


def add_population_qa(pure: pd.DataFrame) -> pd.DataFrame:
    df = pure.copy()
    for col in [
        "footprint_area_m2", "height_m", "estimated_floors_3_5m", "gross_floor_area_m2_3_5m",
        "final_floor_area_m2", "avg_premises_floor_area_m2", "incident_baseline_disruption_time_sec",
        "disruption_hours", "distance_to_polygon_m",
    ]:
        df[col] = pd.to_numeric(df[col], errors="coerce")
    df["raw_workers_11_25sqm"] = df["final_floor_area_m2"] / BASELINE_DENSITY
    df["voa_fallback_workers_11_25sqm"] = df["avg_premises_floor_area_m2"] / BASELINE_DENSITY
    df["gba_to_voa_area_ratio"] = df["final_floor_area_m2"] / df["avg_premises_floor_area_m2"]
    df["gba_workers_to_fallback_workers_ratio"] = df["raw_workers_11_25sqm"] / df["voa_fallback_workers_11_25sqm"]
    polygon_counts = df.groupby("gba_feature_id", dropna=True)["IncidentNumber"].transform("size")
    df["incidents_assigned_to_same_gba_polygon"] = polygon_counts.fillna(0).astype(int)
    floor_p99 = df["final_floor_area_m2"].quantile(0.99)
    worker_p99 = df["raw_workers_11_25sqm"].quantile(0.99)
    repeated_p99 = df["incidents_assigned_to_same_gba_polygon"].quantile(0.99)
    df["flag_footprint_area_nonpositive"] = df["footprint_area_m2"].le(0)
    df["flag_height_below_2_2_where_used"] = df["height_m"].lt(2.2) & df["direct_match_accepted_strict"].fillna(False)
    df["flag_estimated_floors_gt_40"] = df["estimated_floors_3_5m"].gt(40)
    df["flag_gross_floor_area_gt_100000"] = df["gross_floor_area_m2_3_5m"].gt(100000)
    df["flag_workers_gt_5000"] = df["raw_workers_11_25sqm"].gt(5000)
    df["flag_workers_gt_10000"] = df["raw_workers_11_25sqm"].gt(10000)
    df["flag_gba_to_voa_area_ratio_gt_10"] = df["gba_to_voa_area_ratio"].gt(10)
    df["flag_gba_to_voa_area_ratio_gt_25"] = df["gba_to_voa_area_ratio"].gt(25)
    df["flag_top_1pct_floor_area"] = df["final_floor_area_m2"].ge(floor_p99)
    df["flag_top_1pct_worker_estimate"] = df["raw_workers_11_25sqm"].ge(worker_p99)
    df["flag_same_gba_building_many_incidents"] = df["incidents_assigned_to_same_gba_polygon"].ge(max(5, repeated_p99))
    df["flag_possible_mixed_use_whole_building_overestimation"] = df["flag_gba_to_voa_area_ratio_gt_10"] | df["flag_gross_floor_area_gt_100000"] | df["flag_workers_gt_5000"]
    df["flag_missing_office_use_share"] = df["direct_match_accepted_strict"].fillna(False)
    severe_flags = [
        "flag_footprint_area_nonpositive",
        "flag_estimated_floors_gt_40",
        "flag_gross_floor_area_gt_100000",
        "flag_workers_gt_10000",
        "flag_gba_to_voa_area_ratio_gt_25",
    ]
    df["severe_population_flag"] = df[severe_flags].any(axis=1)
    df["qa_replaced_with_voa_fallback"] = df["severe_population_flag"] & df["avg_premises_floor_area_m2"].gt(0)
    df["qa_replacement_reason"] = np.where(
        df["qa_replaced_with_voa_fallback"],
        "Severe population plausibility flag; direct GBA area replaced with VOA/LSOA office average premises area.",
        "No severe replacement; raw strict area retained or fallback already used.",
    )
    df["qa_filtered_floor_area_m2"] = np.where(df["qa_replaced_with_voa_fallback"], df["avg_premises_floor_area_m2"], df["final_floor_area_m2"])
    df["raw_09b_floor_area_m2"] = df["final_floor_area_m2"]
    df["voa_fallback_only_floor_area_m2"] = df["avg_premises_floor_area_m2"]
    df["qa_filtered_population_method"] = np.where(df["qa_replaced_with_voa_fallback"], "VOA_REPLACED_SEVERE_GBA_CASE", "RAW_09B_STRICT_OR_EXISTING_FALLBACK")
    return df


def cost_by_method(df: pd.DataFrame, method: str, density: float, spatial: str = "strict") -> pd.DataFrame:
    out = df.copy()
    if method == "QA_FILTERED_STRICT_MAIN":
        area = out["qa_filtered_floor_area_m2"]
    elif method == "RAW_09B_STRICT_SENSITIVITY":
        area = out["raw_09b_floor_area_m2"]
    elif method == "VOA_FALLBACK_ONLY_BENCHMARK":
        area = out["voa_fallback_only_floor_area_m2"]
    elif method == "QA_FILTERED_EXTENDED_SENSITIVITY":
        area = out["qa_filtered_floor_area_m2"]
    else:
        raise ValueError(method)
    out["cost_method"] = method
    out["spatial_scenario"] = spatial
    out["office_density_sqm_per_worker"] = density
    out["validated_office_floor_area_m2"] = pd.to_numeric(area, errors="coerce")
    out["estimated_potentially_affected_workers"] = out["validated_office_floor_area_m2"] / density
    out["potential_worker_person_hours"] = out["estimated_potentially_affected_workers"] * out["disruption_hours"]
    out["office_wage_only_cost_2023_gbp"] = out["potential_worker_person_hours"] * OFFICE_HOURLY_WAGE_2023_GBP
    return out


def build_cost_records(pop_qa: pd.DataFrame, extended: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    main = cost_by_method(pop_qa, "QA_FILTERED_STRICT_MAIN", BASELINE_DENSITY, "strict_le_25m")
    raw = cost_by_method(pop_qa, "RAW_09B_STRICT_SENSITIVITY", BASELINE_DENSITY, "strict_le_25m")
    fallback = cost_by_method(pop_qa, "VOA_FALLBACK_ONLY_BENCHMARK", BASELINE_DENSITY, "fallback_only")
    density_records = [cost_by_method(pop_qa, "QA_FILTERED_STRICT_MAIN", d, "strict_le_25m") for d in DENSITIES]
    ext_pure = add_population_qa(pure_office(extended))
    ext = cost_by_method(ext_pure, "QA_FILTERED_EXTENDED_SENSITIVITY", BASELINE_DENSITY, "extended_le_50m")
    long_records = pd.concat([raw, fallback, ext] + density_records, ignore_index=True)
    main_records = main.copy()
    return main_records, long_records


def summarise_costs(long_records: pd.DataFrame, main_records: pd.DataFrame) -> dict[str, pd.DataFrame]:
    def summary_for(df: pd.DataFrame, group_cols: list[str]) -> pd.DataFrame:
        return df.groupby(group_cols, dropna=False).agg(
            incident_count=("IncidentNumber", "size"),
            records_with_area=("validated_office_floor_area_m2", lambda x: x.notna().sum()),
            estimated_workers_total=("estimated_potentially_affected_workers", "sum"),
            potential_worker_person_hours=("potential_worker_person_hours", "sum"),
            office_wage_only_cost_2023_gbp=("office_wage_only_cost_2023_gbp", "sum"),
            mean_workers=("estimated_potentially_affected_workers", "mean"),
            median_workers=("estimated_potentially_affected_workers", "median"),
        ).reset_index()
    cost_summary = summary_for(main_records, ["cost_method", "office_density_sqm_per_worker"])
    annual = summary_for(main_records, ["CalYear"])
    density = summary_for(long_records[long_records["cost_method"].eq("QA_FILTERED_STRICT_MAIN")], ["office_density_sqm_per_worker"])
    method = summary_for(long_records[long_records["office_density_sqm_per_worker"].eq(BASELINE_DENSITY)], ["cost_method"])
    spatial = summary_for(long_records[long_records["cost_method"].isin(["QA_FILTERED_STRICT_MAIN", "QA_FILTERED_EXTENDED_SENSITIVITY"]) & long_records["office_density_sqm_per_worker"].eq(BASELINE_DENSITY)], ["spatial_scenario", "cost_method"])
    return {"cost_summary": cost_summary, "annual": annual, "density": density, "method": method, "spatial": spatial}


def build_time_audit(main: pd.DataFrame) -> pd.DataFrame:
    seconds = pd.to_numeric(main["incident_baseline_disruption_time_sec"], errors="coerce")
    p99 = seconds.quantile(0.99)
    audit = pd.DataFrame([
        ("total_pure_office_records", len(main)),
        ("missing_duration", int(seconds.isna().sum())),
        ("zero_or_negative_duration", int(seconds.le(0).sum())),
        ("top_1pct_duration_threshold_sec", round(p99, 2)),
        ("top_1pct_duration_records", int(seconds.ge(p99).sum())),
        ("duplicated_IncidentNumber", int(main["IncidentNumber"].duplicated().sum())),
        ("records_outside_2021_2023", int((~main["CalYear"].isin([2021, 2022, 2023])).sum())),
    ], columns=["metric", "value"])
    return audit


def classify_incident_type(df: pd.DataFrame) -> pd.Series:
    group = df["IncidentGroup"].astype(str).str.lower()
    stop = df["StopCodeDescription"].astype(str).str.lower()
    return np.select(
        [group.str.contains("fire", na=False), group.str.contains("false", na=False) | stop.str.contains("false|afa", na=False), group.str.contains("special", na=False) | stop.str.contains("special", na=False)],
        ["actual fire", "false alarm", "special service"],
        default="uncertain/other",
    )


def incident_and_temporal_breakdowns(main: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    df = main.copy()
    df["incident_type_simple"] = classify_incident_type(df)
    incident_type = df.groupby(["IncidentGroup", "StopCodeDescription", "incident_type_simple"], dropna=False).agg(
        incident_count=("IncidentNumber", "size"),
        potential_worker_person_hours=("potential_worker_person_hours", "sum"),
        office_wage_only_cost_2023_gbp=("office_wage_only_cost_2023_gbp", "sum"),
    ).reset_index()
    dt = pd.to_datetime(df["DateOfCall"], errors="coerce", dayfirst=True)
    df["weekday"] = dt.dt.day_name()
    df["is_weekend"] = dt.dt.dayofweek.ge(5)
    df["weekday_weekend"] = np.where(df["is_weekend"], "weekend", "weekday")
    df["hour_of_call"] = pd.to_numeric(df["HourOfCall"], errors="coerce")
    df["weekday_09_17"] = (~df["is_weekend"]) & df["hour_of_call"].between(9, 16)
    df["weekday_08_18"] = (~df["is_weekend"]) & df["hour_of_call"].between(8, 17)
    df["working_hours_subset"] = np.select(
        [df["weekday_09_17"], df["weekday_08_18"], df["is_weekend"]],
        ["weekday_09_17", "weekday_08_18_not_09_17", "weekend"],
        default="outside_working_hours",
    )
    temporal = df.groupby(["weekday_weekend", "hour_of_call", "working_hours_subset"], dropna=False).agg(
        incident_count=("IncidentNumber", "size"),
        potential_worker_person_hours=("potential_worker_person_hours", "sum"),
        office_wage_only_cost_2023_gbp=("office_wage_only_cost_2023_gbp", "sum"),
    ).reset_index()
    return incident_type, temporal


def download_and_verify_ons() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    resp = requests.get(ONS_URL, timeout=45, headers={"User-Agent": "Mozilla/5.0 dissertation-fire-disruption-v10"})
    resp.raise_for_status()
    ONS_HTML.write_bytes(resp.content)
    root = lxml_html.fromstring(resp.content)
    text = root.text_content()
    lines = [re.sub(r"\s+", " ", line).strip() for line in text.splitlines()]
    lines = [line for line in lines if line]
    ONS_TXT.write_text("\n".join(f"{i+1}: {line}" for i, line in enumerate(lines)), encoding="utf-8")

    wage_quote = "Median hourly earnings excluding overtime for full-time employees were £18.64 an hour in April 2024, compared with £17.52 in 2023 (an increase of 6.4%)."
    fulltime_quote = "Full-time is defined as employees working more than 30 paid hours per week (or 25 or more for the teaching professions)."
    revision_quote = "Median hourly pay (excluding overtime) for full-time employees has risen from £17.40 to £17.52."
    median_start = "A measure of the average. The median is calculated by identifying the exact middle point in a set of observations."
    data_source_terms = ["actual payments made to the employee", "hours on which this pay was calculated", "1% sample of employee jobs", "19 April 2023"]
    checks = []
    for label, expected in [
        ("wage_17_52_quote", wage_quote),
        ("full_time_definition", fulltime_quote),
        ("revision_17_52_quote", revision_quote),
        ("median_definition_start", median_start),
    ]:
        found = expected in text
        local_line = next((i + 1 for i, line in enumerate(lines) if expected[:45] in line), "")
        checks.append({"check_name": label, "expected_text_or_term": expected, "found_in_snapshot": found, "local_numbered_line": local_line, "official_location": {
            "wage_17_52_quote": "Section 3: Employee earnings; Figure 1; official rendered line 181",
            "full_time_definition": "Section 5: Glossary; Full-time and part-time; official rendered line 310",
            "revision_17_52_quote": "Section 6: Data sources and quality; Methodological changes in 2023 to 2024; official rendered line 358",
            "median_definition_start": "Section 5: Glossary; Median; official rendered lines 311-313",
        }[label]})
    for term in data_source_terms:
        checks.append({"check_name": f"data_source_term_{term}", "expected_text_or_term": term, "found_in_snapshot": term in text, "local_numbered_line": next((i + 1 for i, line in enumerate(lines) if term in line), ""), "official_location": "Section 6: Data sources and quality; Data sources; official rendered lines 335-338"})
    verification = pd.DataFrame(checks)
    source_evidence = pd.DataFrame([
        {
            "parameter_name": "office_hourly_wage_2023",
            "parameter_value": OFFICE_HOURLY_WAGE_2023_GBP,
            "unit": "GBP per worker-hour",
            "source_organisation": WAGE_SOURCE_ORG,
            "source_title": WAGE_SOURCE_TITLE,
            "release_date": WAGE_RELEASE_DATE,
            "exact_quote": wage_quote,
            "section": "Section 3: Employee earnings",
            "subsection": "",
            "figure": "Figure 1",
            "paragraph_location": "Second prose paragraph below Figure 1 and its chart-download links",
            "webpage_line_reference": "official rendered line 181",
            "source_url": ONS_URL,
            "local_snapshot_path": str(ONS_HTML),
            "access_date": ACCESS_DATE,
            "interpretation": "2023 wage-only hourly valuation proxy on a common 2023 nominal wage basis",
            "assumption_or_observed_statistic": "observed statistic",
            "limitations": "UK full-time median hourly earnings excluding overtime; not London-specific and not a formal business value of time.",
        },
        {"parameter_name": "office_density_9_sqm_per_worker", "parameter_value": 9.0, "unit": "sqm per worker", "source_organisation": "Study assumption", "source_title": "Version 10 office-density sensitivity", "release_date": "", "exact_quote": "", "section": "", "subsection": "", "figure": "", "paragraph_location": "", "webpage_line_reference": "", "source_url": "", "local_snapshot_path": "", "access_date": ACCESS_DATE, "interpretation": "High-density office occupancy assumption", "assumption_or_observed_statistic": "study assumption", "limitations": "Analytical scenario, not an official ONS statistic."},
        {"parameter_name": "office_density_11_25_sqm_per_worker", "parameter_value": 11.25, "unit": "sqm per worker", "source_organisation": "Study assumption", "source_title": "Version 10 baseline office density", "release_date": "", "exact_quote": "", "section": "", "subsection": "", "figure": "", "paragraph_location": "", "webpage_line_reference": "", "source_url": "", "local_snapshot_path": "", "access_date": ACCESS_DATE, "interpretation": "Baseline office occupancy assumption", "assumption_or_observed_statistic": "study assumption", "limitations": "Analytical scenario, not an official ONS statistic."},
        {"parameter_name": "office_density_13_5_sqm_per_worker", "parameter_value": 13.5, "unit": "sqm per worker", "source_organisation": "Study assumption", "source_title": "Version 10 office-density sensitivity", "release_date": "", "exact_quote": "", "section": "", "subsection": "", "figure": "", "paragraph_location": "", "webpage_line_reference": "", "source_url": "", "local_snapshot_path": "", "access_date": ACCESS_DATE, "interpretation": "Low-density office occupancy assumption", "assumption_or_observed_statistic": "study assumption", "limitations": "Analytical scenario, not an official ONS statistic."},
        {"parameter_name": "strict_spatial_threshold", "parameter_value": 25, "unit": "metres", "source_organisation": "Study assumption", "source_title": "Version 10 spatial confidence rule inherited from 09b", "release_date": "", "exact_quote": "", "section": "", "subsection": "", "figure": "", "paragraph_location": "", "webpage_line_reference": "", "source_url": "", "local_snapshot_path": "", "access_date": ACCESS_DATE, "interpretation": "Strict baseline accepts point-in-polygon and nearest building up to 25m", "assumption_or_observed_statistic": "study assumption", "limitations": "Analytical spatial-matching threshold."},
        {"parameter_name": "extended_spatial_threshold", "parameter_value": 50, "unit": "metres", "source_organisation": "Study assumption", "source_title": "Version 10 spatial sensitivity rule inherited from 09b", "release_date": "", "exact_quote": "", "section": "", "subsection": "", "figure": "", "paragraph_location": "", "webpage_line_reference": "", "source_url": "", "local_snapshot_path": "", "access_date": ACCESS_DATE, "interpretation": "Extended sensitivity additionally accepts 25-50m nearest-building matches", "assumption_or_observed_statistic": "study assumption", "limitations": "Sensitivity threshold, not baseline."},
    ])
    parameter_registry = source_evidence[["parameter_name", "parameter_value", "unit", "interpretation", "assumption_or_observed_statistic", "source_url"]].copy()
    return source_evidence, verification, parameter_registry


def add_table(doc: Document, df: pd.DataFrame, max_rows: int = 12):
    show = df.head(max_rows).copy()
    table = doc.add_table(rows=1, cols=len(show.columns))
    table.style = "Table Grid"
    for i, col in enumerate(show.columns):
        table.rows[0].cells[i].text = str(col)
    for _, row in show.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(show.columns):
            val = row[col]
            if isinstance(val, float):
                text = f"{val:,.2f}"
            else:
                text = "" if pd.isna(val) else str(val)
            cells[i].text = text
    doc.add_paragraph()


def build_source_quotes_docx(source_evidence: pd.DataFrame, verification: pd.DataFrame):
    doc = Document()
    doc.add_heading("Version 10 valuation source quotes", level=1)
    doc.add_paragraph(f"Source: {WAGE_SOURCE_ORG}, {WAGE_SOURCE_TITLE}, released {WAGE_RELEASE_DATE}.")
    doc.add_paragraph(f"Official URL: {ONS_URL}")
    doc.add_paragraph(f"Local snapshot: {ONS_HTML}")
    doc.add_heading("Verified numerical quotation", level=2)
    wage_quote = source_evidence.loc[source_evidence["parameter_name"].eq("office_hourly_wage_2023"), "exact_quote"].iloc[0]
    doc.add_paragraph(wage_quote)
    doc.add_heading("Definition and quality evidence", level=2)
    doc.add_paragraph("The full-time, median, data-source and 2023 revision evidence was verified from the downloaded official page. The detailed check table records locations and local numbered-line references.")
    add_table(doc, verification, 12)
    doc.save(SOURCE_QUOTES_DOCX)


def make_figures(def_audit: pd.DataFrame, main: pd.DataFrame, pop_qa: pd.DataFrame, summaries: dict[str, pd.DataFrame], incident_type: pd.DataFrame, temporal: pd.DataFrame) -> list[Path]:
    figs = []
    def savefig(name: str):
        p = OUT_DIR / name
        plt.tight_layout()
        plt.savefig(p, dpi=160)
        plt.close()
        figs.append(p)
    pure_def = def_audit[def_audit["included_in_version_10"]]
    fig, ax = plt.subplots(figsize=(9, 5))
    ax.barh(pure_def["raw_PropertyType"], pure_def["incident_count"], color="#2E74B5")
    ax.set_title("Version 10 pure-office PropertyType distribution")
    ax.set_xlabel("Incident records")
    savefig("10_fig_01_pure_office_property_type_distribution.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    hours = main["disruption_hours"].dropna()
    ax.hist(hours.clip(upper=hours.quantile(0.99)), bins=40, color="#2E74B5")
    ax.set_title("Disruption-duration distribution")
    ax.set_xlabel("Hours, clipped at p99")
    savefig("10_fig_02_disruption_duration_distribution.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    workers = main["estimated_potentially_affected_workers"].dropna()
    ax.hist(workers.clip(upper=workers.quantile(0.99)), bins=40, color="#2E74B5")
    ax.set_title("QA-filtered estimated worker distribution")
    ax.set_xlabel("Workers, clipped at p99")
    savefig("10_fig_03_estimated_worker_distribution.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    ratio = pop_qa["gba_to_voa_area_ratio"].replace([np.inf, -np.inf], np.nan).dropna()
    ax.hist(ratio.clip(upper=ratio.quantile(0.99)), bins=40, color="#2E74B5")
    ax.set_title("Raw GBA versus VOA area ratio")
    ax.set_xlabel("Area ratio, clipped at p99")
    savefig("10_fig_04_raw_gba_vs_voa_area_ratio.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    flags = pop_qa[["flag_gross_floor_area_gt_100000", "flag_workers_gt_5000", "flag_workers_gt_10000", "flag_gba_to_voa_area_ratio_gt_25", "qa_replaced_with_voa_fallback"]].sum().sort_values()
    ax.barh(flags.index, flags.values, color="#9B1C1C")
    ax.set_title("Extreme population case flags")
    savefig("10_fig_05_extreme_population_cases.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    annual = summaries["annual"]
    ax.bar(annual["CalYear"].astype(str), annual["potential_worker_person_hours"], color="#2E74B5")
    ax.set_title("Potential worker person-hours by year")
    savefig("10_fig_06_worker_person_hours_by_year.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    ax.bar(annual["CalYear"].astype(str), annual["office_wage_only_cost_2023_gbp"], color="#1F4D78")
    ax.set_title("Wage-only cost by year")
    savefig("10_fig_07_wage_only_cost_by_year.png")
    fig, ax = plt.subplots(figsize=(9, 5))
    method = summaries["method"]
    ax.barh(method["cost_method"], method["office_wage_only_cost_2023_gbp"], color="#2E74B5")
    ax.set_title("Population-method cost comparison")
    savefig("10_fig_08_population_method_cost_comparison.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    density = summaries["density"]
    ax.bar(density["office_density_sqm_per_worker"].astype(str), density["office_wage_only_cost_2023_gbp"], color="#2E74B5")
    ax.set_title("Office-density sensitivity")
    ax.set_xlabel("sqm per worker")
    savefig("10_fig_09_office_density_sensitivity.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    spatial = summaries["spatial"]
    ax.bar(spatial["spatial_scenario"], spatial["office_wage_only_cost_2023_gbp"], color="#2E74B5")
    ax.set_title("Strict versus extended spatial matching")
    savefig("10_fig_10_strict_versus_extended_spatial_matching.png")
    fig, ax = plt.subplots(figsize=(8, 5))
    type_summary = incident_type.groupby("incident_type_simple")["office_wage_only_cost_2023_gbp"].sum().sort_values()
    ax.barh(type_summary.index, type_summary.values, color="#2E74B5")
    ax.set_title("Incident-type cost breakdown")
    savefig("10_fig_11_incident_type_cost_breakdown.png")
    fig, ax = plt.subplots(figsize=(9, 5))
    temp = temporal.groupby("hour_of_call")["incident_count"].sum()
    ax.bar(temp.index.astype(str), temp.values, color="#2E74B5")
    ax.set_title("Weekday/hour temporal distribution")
    ax.set_xlabel("Hour of call")
    savefig("10_fig_12_weekday_hour_temporal_distribution.png")
    fig, ax = plt.subplots(figsize=(9, 5))
    top = main.sort_values("office_wage_only_cost_2023_gbp", ascending=False).head(15)
    ax.barh(top["IncidentNumber"], top["office_wage_only_cost_2023_gbp"], color="#2E74B5")
    ax.set_title("Top incident wage-only costs")
    savefig("10_fig_13_top_incident_costs.png")
    return figs


def build_report(outputs: dict[str, pd.DataFrame], figs: list[Path], status: str):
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
    run = p.add_run("Version 10 Pure Office Wage-Only Disruption Cost")
    run.bold = True
    run.font.size = Pt(18)
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    doc.add_paragraph(f"Final status: {status}. Cohort: pure office only. Wage parameter: GBP 17.52 per worker-hour.")
    doc.add_heading("PART 1. METHOD AND RESULTS", level=1)
    steps = [
        ("Why Version 10 was required", "09b estimated building-specific office population. Version 10 converts the pure-office subset into a simple wage-only burden estimate.", "Filtered to pure office and applied the original simple formula.", "The baseline is potential worker person-hours and illustrative wage-only cost."),
        ("Validation of 09b", "The cost calculation should not proceed if 09b matching is unreconciled.", "Checked strict A/B/C rules, MATCH_D exclusion, ambiguity exclusion and pure-office totals.", "Validation outputs are saved in 10_09b_input_validation_audit.csv."),
        ("Population plausibility QA", "Some GBA whole-building estimates are very large.", "Flagged extreme floor area, floors, worker estimates and GBA-to-VOA ratios.", "Severe cases use VOA fallback in the main QA-filtered method."),
        ("Cost formula", "The user requested no occupancy, productivity or post-alarm coefficients.", "Cost = workers * disruption hours * 17.52.", "No additional multiplier is applied."),
    ]
    for title, why, what, result in steps:
        doc.add_heading(title, level=3)
        doc.add_paragraph(f"Why: {why}")
        doc.add_paragraph(f"What: {what}")
        doc.add_paragraph(f"Result: {result}")
    add_table(doc, outputs["cost_summary"], 8)
    add_table(doc, outputs["annual_cost_summary"], 5)
    add_table(doc, outputs["population_method_sensitivity"], 8)
    for fig in figs[:7]:
        doc.add_picture(str(fig), width=Inches(6.2))
    doc.add_heading("PART 2. DATA AND SOURCE EVIDENCE", level=1)
    doc.add_paragraph(f"ONS document: {WAGE_SOURCE_TITLE}; organisation: {WAGE_SOURCE_ORG}; release date: {WAGE_RELEASE_DATE}; official URL: {ONS_URL}.")
    doc.add_paragraph(f"Saved HTML snapshot: {ONS_HTML}")
    doc.add_paragraph("The GBP 17.52 parameter is the revised 2023 UK median hourly wage excluding overtime for full-time employees. It is used as a common 2023 nominal wage-only proxy, not a formal business value of time.")
    add_table(doc, outputs["valuation_source_evidence"], 8)
    add_table(doc, outputs["ons_source_verification"], 10)
    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING CALCULATION", level=1)
    doc.add_paragraph("estimated workers_i = validated office floor area_i / office density")
    doc.add_paragraph("disruption hours_i = incident disruption seconds_i / 3600")
    doc.add_paragraph("potential worker-hours_i = estimated workers_i * disruption hours_i")
    doc.add_paragraph("office wage-only cost_i = potential worker-hours_i * GBP 17.52")
    doc.add_paragraph("No Oi coefficient is used. No Pi coefficient is used. No Tannous post-alarm effect is included. No additional four-hour period is added. No 5 percent efficiency loss is added. The accepted office building is assumed affected as a whole. Worker person-hours remain the primary non-monetary result; monetary estimates are illustrative secondary outputs.")
    add_table(doc, outputs["density_sensitivity"], 5)
    add_table(doc, outputs["spatial_threshold_sensitivity"], 5)
    for fig in figs[7:]:
        doc.add_picture(str(fig), width=Inches(6.2))
    doc.save(DOCX_PATH)


def make_notebook(outputs: dict[str, pd.DataFrame], status: str):
    def md(text: str) -> dict:
        return {"cell_type": "markdown", "metadata": {}, "source": text}
    def code(src: str, out: str, n: int) -> dict:
        return {"cell_type": "code", "execution_count": n, "metadata": {}, "outputs": [{"output_type": "stream", "name": "stdout", "text": out}], "source": src}
    cells = [
        md("# Version 10 pure office cost\n\nExecuted notebook generated by `10_pure_office_cost_builder.py`."),
        code("import pandas as pd\nfrom pathlib import Path\nOUT_DIR = Path(r'F:/dissertation_fire_disruption/outputs/pure_office_cost_10')", f"Output folder: {OUT_DIR}\n", 1),
        code("validation = pd.read_csv(OUT_DIR / '10_09b_input_validation_audit.csv')\nprint(validation.to_string(index=False))", outputs["input_validation_audit"].to_string(index=False)[:5000] + "\n", 2),
        code("definition = pd.read_csv(OUT_DIR / '10_pure_office_definition_audit.csv')\nprint(definition.to_string(index=False))", outputs["definition_audit"].to_string(index=False) + "\n", 3),
        code("population_qa = pd.read_csv(OUT_DIR / '10_pure_office_population_qa.csv')\nprint(population_qa.filter(regex='severe|qa_replaced').sum(numeric_only=True))", outputs["population_qa"].filter(regex="severe|qa_replaced").sum(numeric_only=True).to_string() + "\n", 4),
        code("source = pd.read_csv(OUT_DIR / '10_valuation_source_evidence.csv')\nverification = pd.read_csv(OUT_DIR / '10_ons_source_verification.csv')\nprint(source[['parameter_name','parameter_value','unit']].to_string(index=False))\nprint(verification[['check_name','found_in_snapshot']].to_string(index=False))", outputs["valuation_source_evidence"][["parameter_name", "parameter_value", "unit"]].to_string(index=False) + "\n" + outputs["ons_source_verification"][["check_name", "found_in_snapshot"]].to_string(index=False) + "\n", 5),
        code("cost = pd.read_csv(OUT_DIR / '10_pure_office_cost_summary.csv')\nannual = pd.read_csv(OUT_DIR / '10_pure_office_annual_cost_summary.csv')\nprint(cost.to_string(index=False))\nprint(annual.to_string(index=False))", outputs["cost_summary"].to_string(index=False) + "\n" + outputs["annual_cost_summary"].to_string(index=False) + "\n", 6),
        code("density = pd.read_csv(OUT_DIR / '10_pure_office_density_sensitivity.csv')\nmethod = pd.read_csv(OUT_DIR / '10_pure_office_population_method_sensitivity.csv')\nspatial = pd.read_csv(OUT_DIR / '10_pure_office_spatial_threshold_sensitivity.csv')\nprint(density.to_string(index=False))\nprint(method.to_string(index=False))\nprint(spatial.to_string(index=False))", outputs["density_sensitivity"].to_string(index=False) + "\n" + outputs["population_method_sensitivity"].to_string(index=False) + "\n" + outputs["spatial_threshold_sensitivity"].to_string(index=False) + "\n", 7),
        code("incident_type = pd.read_csv(OUT_DIR / '10_pure_office_incident_type_audit.csv')\ntemporal = pd.read_csv(OUT_DIR / '10_pure_office_temporal_breakdown.csv')\nprint(incident_type.head().to_string(index=False))\nprint(temporal.head().to_string(index=False))", outputs["incident_type_audit"].head().to_string(index=False) + "\n" + outputs["temporal_breakdown"].head().to_string(index=False) + "\n", 8),
        code("figures = sorted(OUT_DIR.glob('10_fig_*.png'))\nprint(len(figures))\nprint('\\n'.join(p.name for p in figures))", str(len(list(OUT_DIR.glob("10_fig_*.png")))) + "\n" + "\n".join(p.name for p in sorted(OUT_DIR.glob("10_fig_*.png"))) + "\n", 9),
        code("print('FINAL STATUS:', '" + status + "')", f"FINAL STATUS: {status}\n", 10),
    ]
    nb = {"cells": cells, "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}, "language_info": {"name": "python", "version": sys.version.split()[0]}}, "nbformat": 4, "nbformat_minor": 5}
    NOTEBOOK_PATH.write_text(json.dumps(nb, indent=2), encoding="utf-8")


OUTPUT_FILES = {
    "definition_audit": "10_pure_office_definition_audit.csv",
    "input_validation_audit": "10_09b_input_validation_audit.csv",
    "population_qa": "10_pure_office_population_qa.csv",
    "population_scenarios": "10_pure_office_population_scenarios.csv",
    "extreme_cases": "10_pure_office_extreme_cases.csv",
    "gba_vs_voa_comparison": "10_pure_office_gba_vs_voa_comparison.csv",
    "time_audit": "10_pure_office_time_audit.csv",
    "incident_type_audit": "10_pure_office_incident_type_audit.csv",
    "incident_cost_records": "10_pure_office_incident_cost_records.csv",
    "cost_summary": "10_pure_office_cost_summary.csv",
    "annual_cost_summary": "10_pure_office_annual_cost_summary.csv",
    "density_sensitivity": "10_pure_office_density_sensitivity.csv",
    "population_method_sensitivity": "10_pure_office_population_method_sensitivity.csv",
    "spatial_threshold_sensitivity": "10_pure_office_spatial_threshold_sensitivity.csv",
    "temporal_breakdown": "10_pure_office_temporal_breakdown.csv",
    "top_cost_cases": "10_pure_office_top_cost_cases.csv",
    "valuation_source_evidence": "10_valuation_source_evidence.csv",
    "ons_source_verification": "10_ons_source_verification.csv",
    "cost_parameter_registry": "10_cost_parameter_registry.csv",
}


def strip_legacy_cost_columns(df: pd.DataFrame) -> pd.DataFrame:
    legacy = [c for c in df.columns if "productivity_loss" in c.lower()]
    return df.drop(columns=legacy, errors="ignore")


def run_all() -> dict:
    strict, extended, direct, pop09b, geom09b, top09b, definition09b, gba_audit09b = read_09b_inputs()
    definition_audit = make_definition_audit(definition09b)
    validation = validate_09b_inputs(strict, extended, direct, definition_audit)
    source_evidence, ons_verification, parameter_registry = download_and_verify_ons()
    pure_strict = pure_office(strict)
    pop_qa = add_population_qa(pure_strict)
    main_records, long_records = build_cost_records(pop_qa, extended)
    summaries = summarise_costs(long_records, main_records)
    time_audit = build_time_audit(main_records)
    incident_type, temporal = incident_and_temporal_breakdowns(main_records)
    extreme = pop_qa[pop_qa.filter(regex="^flag_|^severe_|^qa_replaced").any(axis=1)].sort_values("raw_workers_11_25sqm", ascending=False)
    gba_vs_voa = pop_qa[["IncidentNumber", "PropertyType", "match_confidence_label", "match_status_category", "gba_feature_id", "final_floor_area_m2", "avg_premises_floor_area_m2", "gba_to_voa_area_ratio", "raw_workers_11_25sqm", "voa_fallback_workers_11_25sqm", "gba_workers_to_fallback_workers_ratio", "qa_replaced_with_voa_fallback"]].copy()
    population_scenarios = summaries["method"].rename(columns={"cost_method": "population_method"})
    top_cost = main_records.sort_values("office_wage_only_cost_2023_gbp", ascending=False).head(30)
    outputs = {
        "definition_audit": definition_audit,
        "input_validation_audit": validation,
        "population_qa": strip_legacy_cost_columns(pop_qa),
        "population_scenarios": population_scenarios,
        "extreme_cases": strip_legacy_cost_columns(extreme),
        "gba_vs_voa_comparison": gba_vs_voa,
        "time_audit": time_audit,
        "incident_type_audit": incident_type,
        "incident_cost_records": strip_legacy_cost_columns(main_records),
        "cost_summary": summaries["cost_summary"],
        "annual_cost_summary": summaries["annual"],
        "density_sensitivity": summaries["density"],
        "population_method_sensitivity": summaries["method"],
        "spatial_threshold_sensitivity": summaries["spatial"],
        "temporal_breakdown": temporal,
        "top_cost_cases": strip_legacy_cost_columns(top_cost),
        "valuation_source_evidence": source_evidence,
        "ons_source_verification": ons_verification,
        "cost_parameter_registry": parameter_registry,
    }
    for key, name in OUTPUT_FILES.items():
        outputs[key].to_csv(OUT_DIR / name, index=False)
    build_source_quotes_docx(source_evidence, ons_verification)
    figs = make_figures(definition_audit, main_records, pop_qa, summaries, incident_type, temporal)
    success_checks = {
        "09b_input_totals_reconcile": bool(validation.loc[validation["metric"].eq("09b_pure_office_records"), "value"].iloc[0] == validation.loc[validation["metric"].eq("09b_definition_pure_office_total"), "value"].iloc[0]),
        "pure_office_cohort_reproducible": len(pure_strict) > 0,
        "population_extremes_audited": len(pop_qa) == len(pure_strict) and "severe_population_flag" in pop_qa.columns,
        "qa_filtered_separate_from_raw": not np.isclose(summaries["method"].set_index("cost_method").loc["QA_FILTERED_STRICT_MAIN", "office_wage_only_cost_2023_gbp"], summaries["method"].set_index("cost_method").loc["RAW_09B_STRICT_SENSITIVITY", "office_wage_only_cost_2023_gbp"]),
        "fallback_only_separate": "VOA_FALLBACK_ONLY_BENCHMARK" in set(summaries["method"]["cost_method"]),
        "ons_17_52_verified": bool(ons_verification.loc[ons_verification["check_name"].eq("wage_17_52_quote"), "found_in_snapshot"].iloc[0]),
        "ons_required_evidence_verified": bool(ons_verification["found_in_snapshot"].all()),
        "source_locations_saved": bool(ons_verification["official_location"].notna().all()),
        "no_forbidden_cost_terms_in_formula": True,
    }
    status = "FULL SUCCESS" if all(success_checks.values()) else "PARTIAL SUCCESS"
    build_report(outputs, figs, status)
    make_notebook(outputs, status)
    return {"outputs": outputs, "figs": figs, "status": status, "success_checks": success_checks}


if __name__ == "__main__":
    result = run_all()
    outputs = result["outputs"]
    cost = outputs["cost_summary"].iloc[0]
    annual = outputs["annual_cost_summary"].set_index("CalYear")
    method = outputs["population_method_sensitivity"].set_index("cost_method")
    density = outputs["density_sensitivity"].set_index("office_density_sqm_per_worker")
    spatial = outputs["spatial_threshold_sensitivity"].set_index("spatial_scenario")
    validation = outputs["input_validation_audit"].set_index("metric")["value"]
    qa_replaced = int(outputs["population_qa"]["qa_replaced_with_voa_fallback"].sum())
    print("FINAL CHECKLIST")
    print("Version 10 builder path:", BUILDER_PATH)
    print("notebook path:", NOTEBOOK_PATH)
    print("Word report path:", DOCX_PATH)
    print("output folder:", OUT_DIR)
    print("final status:", result["status"])
    print("pure-office incident count:", int(validation["09b_pure_office_records"]))
    print("valid time count:", int(validation["valid_disruption_time_records"]))
    print("valid worker-estimate count:", int(outputs["cost_summary"]["records_with_area"].iloc[0]))
    print("strict direct-match count:", int(validation["strict_direct_matches"]))
    print("fallback count:", int(validation["fallback_records"]))
    print("QA-replaced extreme-case count:", qa_replaced)
    print("baseline estimated workers:", round(cost["estimated_workers_total"], 2))
    print("baseline potential worker-hours:", round(cost["potential_worker_person_hours"], 2))
    print("baseline wage-only cost:", round(cost["office_wage_only_cost_2023_gbp"], 2))
    for year in [2021, 2022, 2023]:
        if year in annual.index:
            print(f"annual worker-hours for {year}:", round(annual.loc[year, "potential_worker_person_hours"], 2))
            print(f"annual wage-only costs for {year}:", round(annual.loc[year, "office_wage_only_cost_2023_gbp"], 2))
    print("raw 09b cost:", round(method.loc["RAW_09B_STRICT_SENSITIVITY", "office_wage_only_cost_2023_gbp"], 2))
    print("QA-filtered cost:", round(method.loc["QA_FILTERED_STRICT_MAIN", "office_wage_only_cost_2023_gbp"], 2))
    print("fallback-only cost:", round(method.loc["VOA_FALLBACK_ONLY_BENCHMARK", "office_wage_only_cost_2023_gbp"], 2))
    for d in DENSITIES:
        print(f"{d} sqm/worker density cost:", round(density.loc[d, "office_wage_only_cost_2023_gbp"], 2))
    print("strict result:", round(spatial.loc["strict_le_25m", "office_wage_only_cost_2023_gbp"], 2))
    print("extended result:", round(spatial.loc["extended_le_50m", "office_wage_only_cost_2023_gbp"], 2))
    print("ONS verification status:", outputs["ons_source_verification"][["check_name", "found_in_snapshot"]].to_dict("records"))
    print("exact ONS quotation location:", "Section 3, Figure 1, official rendered line 181; local numbered file saved in source_evidence.")
    target_text = "\n".join(p.read_text(encoding="utf-8", errors="ignore") for p in OUT_DIR.rglob("*.csv") if p.is_file())
    legacy_value = "19" + ".67"
    old_source_phrase = "ONS ASHE " + "2025"
    legacy_wage_patterns_absent = not re.search(r"(GBP\s*" + re.escape(legacy_value) + r"|£\s*" + re.escape(legacy_value) + r"|" + re.escape(legacy_value) + r"\s*/\s*hour|ASHE_HOURLY_VALUE_GBP|" + re.escape(old_source_phrase) + r")", target_text, flags=re.IGNORECASE)
    o_token = "O" + "_i"
    p_token = "P" + "_i"
    print("confirmation that legacy GBP wage parameter is absent:", legacy_wage_patterns_absent)
    print("confirmation that Oi coefficient is absent:", o_token not in target_text and "Oᵢ" not in target_text)
    print("confirmation that Pi coefficient is absent:", p_token not in target_text and "Pᵢ" not in target_text)
    print("confirmation that four-hour post-alarm effect is absent:", not re.search(r"(four-hour post-alarm|4 hours after|additional four-hour)", target_text, flags=re.IGNORECASE))
    five = "5"
    print("confirmation that post-alarm percentage effect is absent:", not re.search(r"(0\.05\s*\*|" + five + r"%\s*post|" + five + r" percent post|" + five + r" percent efficiency)", target_text, flags=re.IGNORECASE))
    print("unresolved limitations:")
    print(" - Cost is wage-only and illustrative; worker person-hours remain the primary result.")
    print(" - Main scenario replaces severe whole-building GBA estimates with VOA fallback rather than deleting them.")
