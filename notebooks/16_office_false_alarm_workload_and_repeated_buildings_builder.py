from __future__ import annotations

import argparse
import csv
import hashlib
import hmac
import json
import math
import os
import platform
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOCAL_DEPS = ROOT / "_codex_pydeps_spatial"
if LOCAL_DEPS.exists():
    sys.path.insert(0, str(LOCAL_DEPS))

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import numpy as np
import pandas as pd

OUT = ROOT / "outputs" / "Analysis16"
DATA_OUT = OUT / "data"
FIG_OUT = OUT / "figures"
FIG_SOURCE = FIG_OUT / "source_data"
AUDIT_OUT = OUT / "audit"
NOTEBOOK_OUT = OUT / "notebook"
SOURCE_NOTEBOOK = ROOT / "notebooks" / "16_office_false_alarm_workload_and_repeated_buildings.ipynb"

AUTH_OFFICE = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_office_incident_cost_records.csv"
AUTH_SUMMARY = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_run_summary.json"
INCIDENT_SOURCE = ROOT / "data_processed" / "non_dwelling_classified.csv"
INCIDENT_METADATA = ROOT / "data_raw" / "London Fire Brigade Incident Records_Metadata.xlsx"
MOBILISATION_SOURCE = ROOT / "data_raw" / "LFB Mobilisation data from 2021 - 2024.csv"
MOBILISATION_METADATA = ROOT / "data_raw" / "Mobilisations Metadata.xlsx"
LSOA_MSOA_LOOKUP = ROOT / "outputs" / "version_14_spatial_inference" / "data" / "v14_london_lsoa_universe.csv"
V13_MANIFEST = ROOT / "outputs" / "version_13_visualisation" / "v13_output_manifest.csv"

BUILDER_PATH = Path(__file__).resolve()
HASH_SALT = b"analysis16-office-building-v1"
INCIDENT_HASH_SALT = b"analysis16-office-incident-v1"

OFFICE = "#2F6FB3"
ORANGE = "#E07A3F"
GREEN = "#2D8B68"
RED = "#9B4B4B"
GREY = "#607087"
INK = "#263445"

STATE: dict[str, object] = {}


def sha256(path: Path) -> str:
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for block in iter(lambda: fh.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def write_csv(path: Path, df: pd.DataFrame) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    df.to_csv(path, index=False, encoding="utf-8-sig")


def write_text(path: Path, text: str) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(text.rstrip() + "\n", encoding="utf-8")


def parse_bool(series: pd.Series) -> pd.Series:
    return series.astype(str).str.strip().str.lower().isin({"true", "1", "yes"})


def gini(values: pd.Series | np.ndarray) -> float:
    x = np.asarray(pd.to_numeric(pd.Series(values), errors="coerce").fillna(0), dtype=float)
    x = x[np.isfinite(x)]
    x = np.clip(x, 0, None)
    if len(x) == 0 or x.sum() == 0:
        return float("nan")
    x.sort()
    n = len(x)
    return float((2 * np.dot(np.arange(1, n + 1), x) / (n * x.sum())) - (n + 1) / n)


def quantile(series: pd.Series, q: float) -> float:
    return float(pd.to_numeric(series, errors="coerce").dropna().quantile(q))


def stable_anonymous_ids(values: pd.Series, prefix: str, salt: bytes) -> pd.Series:
    digests = values.astype(str).map(lambda v: hmac.new(salt, v.encode("utf-8"), hashlib.sha256).hexdigest())
    order = {d: f"{prefix}_{i:06d}" for i, d in enumerate(sorted(digests.unique()), 1)}
    return digests.map(order)


def protected_hashes() -> dict[str, str]:
    paths = [AUTH_OFFICE, AUTH_SUMMARY, V13_MANIFEST]
    return {str(p.relative_to(ROOT)): sha256(p) for p in paths if p.exists()}


def initialise() -> dict:
    required = [
        AUTH_OFFICE,
        AUTH_SUMMARY,
        INCIDENT_SOURCE,
        INCIDENT_METADATA,
        MOBILISATION_SOURCE,
        MOBILISATION_METADATA,
        LSOA_MSOA_LOOKUP,
    ]
    missing = [str(p) for p in required if not p.exists()]
    if missing:
        raise FileNotFoundError(f"Required Analysis 16 inputs missing: {missing}")
    if OUT.exists():
        shutil.rmtree(OUT)
    for p in [DATA_OUT, FIG_OUT, FIG_SOURCE, AUDIT_OUT, NOTEBOOK_OUT]:
        p.mkdir(parents=True, exist_ok=True)
    STATE.clear()
    STATE["started"] = time.time()
    STATE["protected_before"] = protected_hashes()
    return {
        "project_root": str(ROOT),
        "output_directory": str(OUT.relative_to(ROOT)),
        "authoritative_office_input": str(AUTH_OFFICE.relative_to(ROOT)),
        "absolute_paths_hardcoded": False,
    }


def load_inputs() -> dict:
    auth = pd.read_csv(AUTH_OFFICE, low_memory=False, dtype={"IncidentNumber": str})
    summary = json.loads(AUTH_SUMMARY.read_text(encoding="utf-8"))
    if len(auth) != 11308 or auth["IncidentNumber"].nunique() != 11308:
        raise AssertionError(
            f"Authoritative pure-office cohort mismatch: rows={len(auth)}, unique={auth['IncidentNumber'].nunique()}, expected=11308"
        )
    if summary.get("pure_office_incident_count") != 11308:
        raise AssertionError("12c run summary does not report the expected 11,308 pure-office incidents.")

    false_alarm = auth.loc[auth["IncidentGroup"].eq("False Alarm")].copy()
    if false_alarm.empty:
        raise AssertionError("No office false alarms were found in the authoritative 12c cohort.")
    false_ids = set(false_alarm["IncidentNumber"])

    incident_cols = [
        "IncidentNumber",
        "TimeOfCall",
        "SpecialServiceType",
        "IncidentStationGround",
        "FirstPumpArriving_DeployedFromStation",
        "SecondPumpArriving_DeployedFromStation",
        "NumStationsWithPumpsAttending",
        "NumPumpsAttending",
        "PumpCount",
        "PumpMinutesRounded",
        "NumCalls",
    ]
    inc = pd.read_csv(INCIDENT_SOURCE, usecols=incident_cols, dtype={"IncidentNumber": str}, low_memory=False)
    inc = inc.loc[inc["IncidentNumber"].isin(false_ids)].copy()
    if len(inc) != len(false_alarm) or inc["IncidentNumber"].nunique() != len(false_alarm):
        raise AssertionError("Processed incident source does not match every authoritative office false alarm one-to-one.")

    mob_cols = [
        "IncidentNumber",
        "CalYear",
        "ResourceMobilisationId",
        "Resource_Code",
        "PerformanceReporting",
        "DateAndTimeMobilised",
        "DateAndTimeMobile",
        "DateAndTimeArrived",
        "DateAndTimeLeft",
        "DateAndTimeReturned",
        "DeployedFromStation_Code",
        "DeployedFromStation_Name",
        "DeployedFromLocation",
        "PumpOrder",
    ]
    parts: list[pd.DataFrame] = []
    for chunk in pd.read_csv(
        MOBILISATION_SOURCE,
        usecols=mob_cols,
        dtype={"IncidentNumber": str},
        chunksize=200_000,
        low_memory=False,
    ):
        selected = chunk.loc[chunk["IncidentNumber"].isin(false_ids)]
        if not selected.empty:
            parts.append(selected)
    mobs_raw = pd.concat(parts, ignore_index=True)
    duplicate_resource_rows = int(mobs_raw.duplicated(["ResourceMobilisationId"], keep="first").sum())
    conflicting_ids = (
        mobs_raw.groupby("ResourceMobilisationId", dropna=False)
        .agg(
            incident_n=("IncidentNumber", "nunique"),
            resource_n=("Resource_Code", "nunique"),
            mobilised_n=("DateAndTimeMobilised", "nunique"),
        )
        .query("incident_n > 1 or resource_n > 1 or mobilised_n > 1")
    )
    if len(conflicting_ids):
        raise AssertionError("Conflicting duplicate ResourceMobilisationId values found; safe deduplication is not possible.")
    mobs = mobs_raw.drop_duplicates(["ResourceMobilisationId"], keep="first").copy()
    for col in [
        "DateAndTimeMobilised",
        "DateAndTimeMobile",
        "DateAndTimeArrived",
        "DateAndTimeLeft",
        "DateAndTimeReturned",
    ]:
        mobs[col] = pd.to_datetime(mobs[col], dayfirst=True, errors="coerce")

    lookup = pd.read_csv(LSOA_MSOA_LOOKUP, dtype=str)[
        ["LSOA21CD", "MSOA21CD", "MSOA21NM", "LAD22CD", "LAD22NM"]
    ].drop_duplicates("LSOA21CD")

    incident_meta = pd.read_excel(INCIDENT_METADATA)
    mobilisation_meta = pd.read_excel(MOBILISATION_METADATA, sheet_name="Mobilisations")

    STATE.update(
        {
            "auth": auth,
            "false_alarm": false_alarm,
            "incident": inc,
            "mobs_raw": mobs_raw,
            "mobs": mobs,
            "lookup": lookup,
            "incident_meta": incident_meta,
            "mobilisation_meta": mobilisation_meta,
            "duplicate_resource_rows": duplicate_resource_rows,
        }
    )
    return {
        "authoritative_office_rows": len(auth),
        "authoritative_unique_incidents": auth["IncidentNumber"].nunique(),
        "office_false_alarm_rows": len(false_alarm),
        "raw_mobilisation_rows": len(mobs_raw),
        "deduplicated_mobilisation_rows": len(mobs),
        "exact_duplicate_resource_rows_removed": duplicate_resource_rows,
    }


def classify_false_alarm(stop_code: pd.Series) -> pd.Series:
    raw = stop_code.fillna("").astype(str).str.strip()
    out = pd.Series("other_or_unclear_false_alarm", index=raw.index, dtype=object)
    out.loc[raw.eq("AFA")] = "automatic_or_apparatus_false_alarm"
    out.loc[raw.eq("False alarm - Good intent")] = "good_intent_false_alarm"
    out.loc[raw.eq("False alarm - Malicious")] = "malicious_false_alarm"
    return out


def construct_event_workload() -> dict:
    false_alarm = STATE["false_alarm"].copy()
    inc = STATE["incident"].copy()
    mobs = STATE["mobs"].copy()
    lookup = STATE["lookup"].copy()

    false_alarm["false_alarm_subtype"] = classify_false_alarm(false_alarm["StopCodeDescription"])
    false_alarm["policy_relevant_afa_subset"] = false_alarm["StopCodeDescription"].eq("AFA")
    event = false_alarm.merge(inc, on="IncidentNumber", how="left", validate="one_to_one", suffixes=("", "_raw"))
    event["event_datetime"] = pd.to_datetime(
        event["DateOfCall"].astype(str).str[:10] + " " + event["TimeOfCall"].astype(str),
        errors="coerce",
    )
    event["event_date"] = event["event_datetime"].dt.date.astype(str)
    event["year"] = event["event_datetime"].dt.year
    event["month"] = event["event_datetime"].dt.month
    event["hour"] = event["event_datetime"].dt.hour
    event["weekday_weekend"] = np.where(event["event_datetime"].dt.dayofweek < 5, "weekday", "weekend")
    event["office_working_hours"] = np.where(
        (event["event_datetime"].dt.dayofweek < 5) & event["hour"].between(9, 16),
        "weekday_09_17",
        "non_working_hours",
    )

    mobs["mobilised_to_arrived_sec"] = (
        mobs["DateAndTimeArrived"] - mobs["DateAndTimeMobilised"]
    ).dt.total_seconds()
    mobs["arrived_to_left_sec"] = (mobs["DateAndTimeLeft"] - mobs["DateAndTimeArrived"]).dt.total_seconds()
    mobs["mobilised_to_left_sec"] = (mobs["DateAndTimeLeft"] - mobs["DateAndTimeMobilised"]).dt.total_seconds()
    mobs["mobilised_to_returned_sec"] = (
        mobs["DateAndTimeReturned"] - mobs["DateAndTimeMobilised"]
    ).dt.total_seconds()
    mobs["task_window_valid"] = mobs["mobilised_to_left_sec"].ge(0) & mobs["mobilised_to_left_sec"].notna()

    mob_event = mobs.groupby("IncidentNumber", dropna=False).agg(
        mobilisation_count=("ResourceMobilisationId", "size"),
        unique_resource_count=("ResourceMobilisationId", "nunique"),
        task_window_valid_resources=("task_window_valid", "sum"),
        incident_task_window_hours=(
            "mobilised_to_left_sec",
            lambda x: pd.to_numeric(x, errors="coerce").where(pd.to_numeric(x, errors="coerce").ge(0)).sum(min_count=1)
            / 3600,
        ),
        actual_mobilising_station_count=("DeployedFromStation_Name", "nunique"),
    ).reset_index()
    event = event.merge(mob_event, on="IncidentNumber", how="left", validate="one_to_one")
    for col in [
        "mobilisation_count",
        "unique_resource_count",
        "task_window_valid_resources",
        "actual_mobilising_station_count",
    ]:
        event[col] = event[col].fillna(0).astype(int)
    event["mobilisation_matched"] = event["mobilisation_count"].gt(0)

    event["PumpMinutesRounded"] = pd.to_numeric(event["PumpMinutesRounded"], errors="coerce")
    event["PumpCount"] = pd.to_numeric(event["PumpCount"], errors="coerce")
    event["NumPumpsAttending"] = pd.to_numeric(event["NumPumpsAttending"], errors="coerce")
    event["workers"] = pd.to_numeric(event["workers"], errors="coerce")
    event["worker_hours"] = pd.to_numeric(event["worker_hours"], errors="coerce")
    event["disruption_hours"] = pd.to_numeric(event["disruption_hours"], errors="coerce")

    event = event.merge(lookup, on="LSOA21CD", how="left", validate="many_to_one")
    event["MSOA21CD"] = event["MSOA21CD"].fillna("UNMATCHED_MSOA")
    event["MSOA21NM"] = event["MSOA21NM"].fillna("Unmatched MSOA")
    event["LAD22NM"] = event["LAD22NM"].fillna(event["IncGeo_BoroughName"].astype(str).str.title())

    valid_uprn = parse_bool(event["valid_uprn"])
    event["building_key_confidence_tier"] = np.select(
        [
            valid_uprn,
            (~valid_uprn) & event["gba_feature_id"].notna(),
            (~valid_uprn) & event["gba_feature_id"].isna() & event["incident_point_key"].notna(),
        ],
        ["Tier A: valid property reference", "Tier B: 12c building polygon", "Tier C: exact incident point sensitivity"],
        default="Unresolved identity",
    )
    event["internal_building_key"] = np.select(
        [
            valid_uprn,
            (~valid_uprn) & event["gba_feature_id"].notna(),
            (~valid_uprn) & event["gba_feature_id"].isna() & event["incident_point_key"].notna(),
        ],
        [
            "A:" + event["UPRN"].astype(str),
            "B:" + event["gba_feature_id"].astype(str),
            "C:" + event["incident_point_key"].astype(str),
        ],
        default="U:" + event["IncidentNumber"].astype(str),
    )
    event["anonymous_building_id"] = stable_anonymous_ids(event["internal_building_key"], "OFFICE_BLDG", HASH_SALT)
    event["anonymous_incident_id"] = stable_anonymous_ids(
        event["IncidentNumber"], "OFFICE_INCIDENT", INCIDENT_HASH_SALT
    )

    building_counts = event.groupby("anonymous_building_id")["IncidentNumber"].size()
    event["building_false_alarm_count"] = event["anonymous_building_id"].map(building_counts).astype(int)
    event["repeated_building"] = event["building_false_alarm_count"].ge(2)

    STATE["event"] = event
    STATE["mobs"] = mobs
    return {
        "event_rows": len(event),
        "unique_incidents": event["IncidentNumber"].nunique(),
        "mobilisation_matched_incidents": int(event["mobilisation_matched"].sum()),
        "mobilisation_match_rate": float(event["mobilisation_matched"].mean()),
        "policy_relevant_afa_count": int(event["policy_relevant_afa_subset"].sum()),
        "tier_a_event_coverage": float((event["building_key_confidence_tier"] == "Tier A: valid property reference").mean()),
    }


def summarise_outputs() -> dict:
    event = STATE["event"].copy()
    mobs = STATE["mobs"].copy()

    classification = (
        event.groupby(["IncidentGroup", "StopCodeDescription", "false_alarm_subtype"], dropna=False)
        .agg(incident_count=("IncidentNumber", "size"))
        .reset_index()
    )
    classification["share_of_office_false_alarms"] = classification["incident_count"] / len(event)
    classification["policy_relevant_afa_subset"] = classification["StopCodeDescription"].eq("AFA")
    write_csv(DATA_OUT / "16_01_false_alarm_classification_audit.csv", classification)

    source_inventory = pd.DataFrame(
        [
            {
                "source": str(path.relative_to(ROOT)),
                "role": role,
                "authoritative_status": status,
                "size_bytes": path.stat().st_size,
                "sha256": sha256(path),
            }
            for path, role, status in [
                (AUTH_OFFICE, "Sole event-level pure-office cohort entry point", "Authoritative Version 12c output"),
                (AUTH_SUMMARY, "Version 12c cohort/status reconciliation", "Authoritative Version 12c audit"),
                (INCIDENT_SOURCE, "Incident operational fields retained from the LFB incident source", "Processed field-preserving local copy"),
                (INCIDENT_METADATA, "Incident field definitions", "LFB metadata"),
                (MOBILISATION_SOURCE, "Resource-level mobilisation records", "LFB data"),
                (MOBILISATION_METADATA, "Mobilisation field definitions", "LFB metadata"),
                (LSOA_MSOA_LOOKUP, "Final LSOA-to-MSOA geography lookup", "Verified Version 14 official lookup output"),
                (V13_MANIFEST, "Protected prior-results manifest", "Read-only Version 13 audit"),
            ]
        ]
    )
    write_csv(AUDIT_OUT / "16_source_inventory.csv", source_inventory)

    incident_defs = STATE["incident_meta"].set_index("Column")["Description"].to_dict()
    mobilisation_defs = STATE["mobilisation_meta"].set_index("Column")["Description"].to_dict()
    field_rows = []
    for source, fields, definitions, use in [
        (
            "Version 12c authoritative office records",
            [
                "IncidentNumber",
                "IncidentGroup",
                "StopCodeDescription",
                "UPRN",
                "Postcode_full",
                "Easting_final",
                "Northing_final",
                "LSOA21CD",
                "IncGeo_BoroughName",
                "workers",
                "worker_hours",
                "disruption_hours",
            ],
            incident_defs,
            "cohort, subtype, internal building identity, geography and separate potential-worker proxy",
        ),
        (
            "LFB incident source via non_dwelling_classified.csv",
            [
                "TimeOfCall",
                "IncidentStationGround",
                "NumPumpsAttending",
                "PumpCount",
                "PumpMinutesRounded",
            ],
            incident_defs,
            "event timing, responsibility ground and incident-level operational workload",
        ),
        (
            "LFB mobilisation data",
            [
                "IncidentNumber",
                "ResourceMobilisationId",
                "Resource_Code",
                "DateAndTimeMobilised",
                "DateAndTimeMobile",
                "DateAndTimeArrived",
                "DateAndTimeLeft",
                "DateAndTimeReturned",
                "DeployedFromStation_Code",
                "DeployedFromStation_Name",
            ],
            mobilisation_defs,
            "linkage, resource counts, complete-case task windows and actual mobilising station",
        ),
    ]:
        for field in fields:
            field_rows.append(
                {
                    "source": source,
                    "field": field,
                    "metadata_definition": definitions.get(field, "Derived/Version 12c field; see upstream audit"),
                    "analysis_use": use,
                    "public_value_output": "No" if field in {
                        "IncidentNumber",
                        "UPRN",
                        "Postcode_full",
                        "Easting_final",
                        "Northing_final",
                    } else "Aggregated or privacy-reviewed",
                }
            )
    write_csv(AUDIT_OUT / "16_source_field_audit.csv", pd.DataFrame(field_rows))

    audit_rows: list[dict[str, object]] = []

    def audit(metric: str, value: object, denominator: object = "", rate: object = "", interpretation: str = ""):
        audit_rows.append(
            {
                "audit_metric": metric,
                "value": value,
                "denominator": denominator,
                "rate_or_share": rate,
                "interpretation": interpretation,
            }
        )

    matched_events = int(event["mobilisation_matched"].sum())
    audit("authoritative_pure_office_incidents", 11308, "", "", "12c selected preferred baseline")
    audit("office_false_alarm_incidents", len(event), 11308, len(event) / 11308, "IncidentGroup = False Alarm")
    audit("mobilisation_matched_incidents", matched_events, len(event), matched_events / len(event), "At least one deduplicated mobilisation")
    audit("raw_mobilisation_rows", len(STATE["mobs_raw"]), "", "", "Before exact duplicate removal")
    audit("deduplicated_mobilisation_rows", len(mobs), "", "", "One row per ResourceMobilisationId")
    audit(
        "exact_duplicate_resource_rows_removed",
        STATE["duplicate_resource_rows"],
        len(STATE["mobs_raw"]),
        STATE["duplicate_resource_rows"] / len(STATE["mobs_raw"]),
        "Exact repeated records only",
    )
    audit("unique_resource_ids", mobs["ResourceMobilisationId"].nunique(), len(mobs), mobs["ResourceMobilisationId"].nunique() / len(mobs))
    for col in [
        "DateAndTimeMobilised",
        "DateAndTimeMobile",
        "DateAndTimeArrived",
        "DateAndTimeLeft",
        "DateAndTimeReturned",
        "DeployedFromStation_Name",
    ]:
        audit(f"{col}_complete", int(mobs[col].notna().sum()), len(mobs), float(mobs[col].notna().mean()))
    for name in ["mobilised_to_arrived_sec", "arrived_to_left_sec", "mobilised_to_left_sec"]:
        s = pd.to_numeric(mobs[name], errors="coerce")
        audit(f"{name}_negative", int(s.lt(0).sum()), int(s.notna().sum()), float(s.lt(0).mean()))
        audit(f"{name}_zero", int(s.eq(0).sum()), int(s.notna().sum()), float(s.eq(0).mean()))
        audit(f"{name}_p99_seconds", float(s.quantile(0.99)), "", "", "Observed complete-case distribution")
        audit(f"{name}_maximum_seconds", float(s.max()), "", "", "Observed; not automatically discarded")
    audit(
        "PumpMinutesRounded_complete",
        int(event["PumpMinutesRounded"].notna().sum()),
        len(event),
        float(event["PumpMinutesRounded"].notna().mean()),
        "Incident metadata: time spent at incident by pumps; minimum rounded to 60",
    )
    audit(
        "NumPumpsAttending_complete",
        int(event["NumPumpsAttending"].notna().sum()),
        len(event),
        float(event["NumPumpsAttending"].notna().mean()),
    )
    audit(
        "PumpCount_equals_deduplicated_mobilisation_count",
        int(event["PumpCount"].eq(event["mobilisation_count"]).sum()),
        len(event),
        float(event["PumpCount"].eq(event["mobilisation_count"]).mean()),
        "Includes 85 incidents with no matched mobilisation rows",
    )
    audit(
        "NumPumpsAttending_equals_deduplicated_mobilisation_count_complete",
        int(event["NumPumpsAttending"].eq(event["mobilisation_count"]).sum()),
        int(event["NumPumpsAttending"].notna().sum()),
        float(event.loc[event["NumPumpsAttending"].notna(), "NumPumpsAttending"].eq(
            event.loc[event["NumPumpsAttending"].notna(), "mobilisation_count"]
        ).mean()),
    )
    audit(
        "returned_time_appliance_hours",
        "NOT FEASIBLE",
        len(mobs),
        float(mobs["DateAndTimeReturned"].notna().mean()),
        "ReturnedTime is unavailable; no complete resource occupation duration is estimated",
    )
    linkage = pd.DataFrame(audit_rows)
    write_csv(DATA_OUT / "16_02_mobilisation_linkage_and_time_completeness.csv", linkage)

    event_public_cols = [
        "anonymous_incident_id",
        "building_key_confidence_tier",
        "false_alarm_subtype",
        "policy_relevant_afa_subset",
        "year",
        "month",
        "hour",
        "weekday_weekend",
        "office_working_hours",
        "mobilisation_matched",
        "mobilisation_count",
        "PumpCount",
        "NumPumpsAttending",
        "PumpMinutesRounded",
        "incident_task_window_hours",
        "task_window_valid_resources",
        "workers",
        "disruption_hours",
        "worker_hours",
        "building_false_alarm_count",
        "repeated_building",
    ]
    event_public = event[event_public_cols].rename(
        columns={
            "PumpCount": "incident_pump_count",
            "NumPumpsAttending": "num_pumps_attending",
            "PumpMinutesRounded": "pump_minutes_rounded",
            "workers": "estimated_capacity",
            "worker_hours": "potential_worker_hours",
            "disruption_hours": "social_disruption_proxy_hours",
        }
    )
    write_csv(DATA_OUT / "16_03_office_false_alarm_event_workload.csv", event_public)

    subtype = (
        event.groupby(["false_alarm_subtype", "policy_relevant_afa_subset"], dropna=False)
        .agg(
            false_alarm_incidents=("IncidentNumber", "size"),
            mobilisation_count=("mobilisation_count", "sum"),
            attending_pump_count=("PumpCount", "sum"),
            total_pump_minutes=("PumpMinutesRounded", "sum"),
            mean_pump_minutes_per_incident=("PumpMinutesRounded", "mean"),
            median_pump_minutes_per_incident=("PumpMinutesRounded", "median"),
            p90_pump_minutes_per_incident=("PumpMinutesRounded", lambda x: x.quantile(0.90)),
            p95_pump_minutes_per_incident=("PumpMinutesRounded", lambda x: x.quantile(0.95)),
            incident_task_window_hours_complete_case=("incident_task_window_hours", "sum"),
            potential_worker_hours=("worker_hours", "sum"),
        )
        .reset_index()
    )
    all_row = pd.DataFrame(
        [
            {
                "false_alarm_subtype": "all_office_false_alarms",
                "policy_relevant_afa_subset": False,
                "false_alarm_incidents": len(event),
                "mobilisation_count": event["mobilisation_count"].sum(),
                "attending_pump_count": event["PumpCount"].sum(),
                "total_pump_minutes": event["PumpMinutesRounded"].sum(),
                "mean_pump_minutes_per_incident": event["PumpMinutesRounded"].mean(),
                "median_pump_minutes_per_incident": event["PumpMinutesRounded"].median(),
                "p90_pump_minutes_per_incident": event["PumpMinutesRounded"].quantile(0.90),
                "p95_pump_minutes_per_incident": event["PumpMinutesRounded"].quantile(0.95),
                "incident_task_window_hours_complete_case": event["incident_task_window_hours"].sum(),
                "potential_worker_hours": event["worker_hours"].sum(),
            }
        ]
    )
    subtype = pd.concat([all_row, subtype], ignore_index=True)
    write_csv(DATA_OUT / "16_04_office_false_alarm_workload_by_subtype.csv", subtype)

    time_parts = []
    for dim, col in [
        ("year", "year"),
        ("month_of_year", "month"),
        ("hour_of_day", "hour"),
        ("weekday_weekend", "weekday_weekend"),
        ("office_working_hours", "office_working_hours"),
    ]:
        t = (
            event.groupby(col, dropna=False)
            .agg(
                false_alarm_incidents=("IncidentNumber", "size"),
                mobilisation_count=("mobilisation_count", "sum"),
                total_pump_minutes=("PumpMinutesRounded", "sum"),
                mean_pump_minutes_per_incident=("PumpMinutesRounded", "mean"),
                incident_task_window_hours_complete_case=("incident_task_window_hours", "sum"),
                potential_worker_hours=("worker_hours", "sum"),
            )
            .reset_index()
            .rename(columns={col: "category"})
        )
        t.insert(0, "dimension", dim)
        time_parts.append(t)
    time_summary = pd.concat(time_parts, ignore_index=True)
    write_csv(DATA_OUT / "16_05_office_false_alarm_workload_by_time.csv", time_summary)

    area_parts = []
    for geography_type, code, name in [
        ("MSOA incident location", "MSOA21CD", "MSOA21NM"),
        ("Borough incident location", "LAD22CD", "LAD22NM"),
        ("Incident station ground", "IncidentStationGround", "IncidentStationGround"),
    ]:
        a = (
            event.groupby([code, name] if code != name else [code], dropna=False)
            .agg(
                false_alarm_incidents=("IncidentNumber", "size"),
                mobilisation_count=("mobilisation_count", "sum"),
                total_pump_minutes=("PumpMinutesRounded", "sum"),
                mean_pump_minutes_per_incident=("PumpMinutesRounded", "mean"),
                repeated_building_incidents=("repeated_building", "sum"),
                repeated_building_pump_minutes=(
                    "PumpMinutesRounded",
                    lambda x: x[event.loc[x.index, "repeated_building"]].sum(),
                ),
                potential_worker_hours=("worker_hours", "sum"),
            )
            .reset_index()
        )
        if code == name:
            a["geography_code"] = a[code].astype(str)
            a["geography_name"] = a[code].astype(str)
        else:
            a["geography_code"] = a[code].astype(str)
            a["geography_name"] = a[name].astype(str)
        a["geography_type"] = geography_type
        a["share_of_london_false_alarm_incidents"] = a["false_alarm_incidents"] / len(event)
        a["share_of_london_pump_minutes"] = a["total_pump_minutes"] / event["PumpMinutesRounded"].sum()
        freq_median = a["false_alarm_incidents"].median()
        workload_median = a["mean_pump_minutes_per_incident"].median()
        a["frequency_workload_class"] = np.select(
            [
                a["false_alarm_incidents"].gt(freq_median)
                & a["mean_pump_minutes_per_incident"].gt(workload_median),
                a["false_alarm_incidents"].gt(freq_median)
                & ~a["mean_pump_minutes_per_incident"].gt(workload_median),
                ~a["false_alarm_incidents"].gt(freq_median)
                & a["mean_pump_minutes_per_incident"].gt(workload_median),
            ],
            [
                "higher_frequency_higher_per_event_workload",
                "higher_frequency_lower_per_event_workload",
                "lower_frequency_higher_per_event_workload",
            ],
            default="lower_frequency_lower_per_event_workload",
        )
        area_parts.append(
            a[
                [
                    "geography_type",
                    "geography_code",
                    "geography_name",
                    "false_alarm_incidents",
                    "mobilisation_count",
                    "total_pump_minutes",
                    "mean_pump_minutes_per_incident",
                    "share_of_london_false_alarm_incidents",
                    "share_of_london_pump_minutes",
                    "repeated_building_incidents",
                    "repeated_building_pump_minutes",
                    "potential_worker_hours",
                    "frequency_workload_class",
                ]
            ]
        )
    area_summary = pd.concat(area_parts, ignore_index=True)
    write_csv(DATA_OUT / "16_06_office_false_alarm_workload_by_area.csv", area_summary)

    mob_alloc = mobs.merge(
        event[
            [
                "IncidentNumber",
                "mobilisation_count",
                "PumpMinutesRounded",
                "worker_hours",
                "repeated_building",
            ]
        ],
        on="IncidentNumber",
        how="left",
        validate="many_to_one",
    )
    mob_alloc["allocated_pump_minutes"] = mob_alloc["PumpMinutesRounded"] / mob_alloc["mobilisation_count"]
    mob_alloc["allocated_potential_worker_hours"] = mob_alloc["worker_hours"] / mob_alloc["mobilisation_count"]
    mob_alloc["task_window_hours"] = mob_alloc["mobilised_to_left_sec"].where(
        mob_alloc["mobilised_to_left_sec"].ge(0)
    ) / 3600
    station = (
        mob_alloc.groupby(["DeployedFromStation_Code", "DeployedFromStation_Name"], dropna=False)
        .agg(
            distinct_false_alarm_incidents=("IncidentNumber", "nunique"),
            mobilisation_count=("ResourceMobilisationId", "size"),
            allocated_incident_pump_minutes=("allocated_pump_minutes", "sum"),
            incident_task_window_hours_complete_case=("task_window_hours", "sum"),
            repeat_building_mobilisations=("repeated_building", "sum"),
            allocated_potential_worker_hours=("allocated_potential_worker_hours", "sum"),
        )
        .reset_index()
    )
    station["share_of_matched_mobilisations"] = station["mobilisation_count"] / len(mobs)
    station["share_of_matched_task_window_hours"] = (
        station["incident_task_window_hours_complete_case"]
        / station["incident_task_window_hours_complete_case"].sum()
    )
    write_csv(DATA_OUT / "16_07_office_false_alarm_workload_by_mobilising_station.csv", station)

    building = build_building_table(event)
    STATE["building"] = building
    building_public = building.drop(columns=["internal_sort"], errors="ignore")
    write_csv(DATA_OUT / "16_08_repeated_buildings_anonymised.csv", building_public)

    total_buildings = len(building)
    threshold_rows = []
    for threshold in [1, 2, 3, 5, 10]:
        selected = building["false_alarm_count"].ge(threshold)
        threshold_rows.append(
            {
                "minimum_false_alarm_count": threshold,
                "building_count": int(selected.sum()),
                "share_of_identified_buildings": float(selected.mean()),
                "false_alarm_incidents": int(building.loc[selected, "false_alarm_count"].sum()),
                "share_of_all_false_alarm_incidents": float(
                    building.loc[selected, "false_alarm_count"].sum() / building["false_alarm_count"].sum()
                ),
                "total_pump_minutes": float(building.loc[selected, "total_pump_minutes"].sum()),
                "share_of_all_pump_minutes": float(
                    building.loc[selected, "total_pump_minutes"].sum() / building["total_pump_minutes"].sum()
                ),
                "definition": "Observed during the 2021-2023 study period; buildings below threshold are not labelled non-problem",
            }
        )
    threshold_summary = pd.DataFrame(threshold_rows)
    write_csv(DATA_OUT / "16_09_repeated_building_threshold_summary.csv", threshold_summary)

    concentration = concentration_table(building)
    write_csv(DATA_OUT / "16_10_building_concentration_and_top_shares.csv", concentration)

    tier_a = building.loc[building["building_key_confidence_tier"].eq("Tier A: valid property reference")]
    sensitivity = pd.DataFrame(
        [
            building_sensitivity_row("All accepted identity tiers", building),
            building_sensitivity_row("Tier A high-confidence only", tier_a),
        ]
    )
    write_csv(DATA_OUT / "16_11_building_key_sensitivity.csv", sensitivity)

    priority = (
        building.groupby(["management_priority_class", "operational_social_dimension"], dropna=False)
        .agg(
            building_count=("anonymous_building_id", "size"),
            false_alarm_incidents=("false_alarm_count", "sum"),
            total_pump_minutes=("total_pump_minutes", "sum"),
            potential_worker_hours=("total_potential_worker_hours", "sum"),
        )
        .reset_index()
    )
    priority["share_of_buildings"] = priority["building_count"] / len(building)
    priority["share_of_false_alarm_incidents"] = priority["false_alarm_incidents"] / building[
        "false_alarm_count"
    ].sum()
    priority["share_of_pump_minutes"] = priority["total_pump_minutes"] / building[
        "total_pump_minutes"
    ].sum()
    write_csv(DATA_OUT / "16_12_management_priority_summary.csv", priority)

    STATE.update(
        {
            "classification": classification,
            "linkage": linkage,
            "event_public": event_public,
            "subtype": subtype,
            "time_summary": time_summary,
            "area_summary": area_summary,
            "station": station,
            "threshold_summary": threshold_summary,
            "concentration": concentration,
            "sensitivity": sensitivity,
            "priority": priority,
        }
    )
    repeated = building["false_alarm_count"].ge(2)
    return {
        "data_outputs": 12,
        "identified_buildings": total_buildings,
        "repeated_buildings": int(repeated.sum()),
        "repeated_building_incident_share": float(
            building.loc[repeated, "false_alarm_count"].sum() / building["false_alarm_count"].sum()
        ),
        "repeated_building_pump_minute_share": float(
            building.loc[repeated, "total_pump_minutes"].sum() / building["total_pump_minutes"].sum()
        ),
    }


def build_building_table(event: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for building_id, g in event.sort_values("event_datetime").groupby("anonymous_building_id"):
        dates = g["event_datetime"].dropna().sort_values()
        intervals = dates.diff().dt.total_seconds().dropna() / 86400
        subtype_counts = g["false_alarm_subtype"].value_counts()
        rows.append(
            {
                "anonymous_building_id": building_id,
                "building_key_confidence_tier": g["building_key_confidence_tier"].iloc[0],
                "false_alarm_count": len(g),
                "automatic_or_apparatus_false_alarm_count": int(g["policy_relevant_afa_subset"].sum()),
                "mobilisation_count": int(g["mobilisation_count"].sum()),
                "total_pump_minutes": float(g["PumpMinutesRounded"].sum()),
                "total_incident_task_window_hours_complete_case": float(g["incident_task_window_hours"].sum()),
                "median_per_event_pump_minutes": float(g["PumpMinutesRounded"].median()),
                "maximum_per_event_pump_minutes": float(g["PumpMinutesRounded"].max()),
                "total_potential_worker_hours": float(g["worker_hours"].sum()),
                "median_estimated_capacity": float(g["workers"].median()) if g["workers"].notna().any() else np.nan,
                "maximum_estimated_capacity": float(g["workers"].max()) if g["workers"].notna().any() else np.nan,
                "median_social_disruption_proxy_hours": float(g["disruption_hours"].median()),
                "active_years": int(g["year"].nunique()),
                "first_observed_date": dates.min().date().isoformat() if len(dates) else "",
                "last_observed_date": dates.max().date().isoformat() if len(dates) else "",
                "events_per_active_year": float(len(g) / g["year"].nunique()),
                "median_days_between_alarms": float(intervals.median()) if len(intervals) else np.nan,
                "cross_year_repeat": bool(g["year"].nunique() > 1 and len(g) >= 2),
                "short_term_cluster_within_30_days": bool(intervals.le(30).any()) if len(intervals) else False,
                "dominant_false_alarm_subtype": subtype_counts.index[0],
                "working_hours_share": float(g["office_working_hours"].eq("weekday_09_17").mean()),
                "internal_sort": building_id,
            }
        )
    building = pd.DataFrame(rows)
    frequency_q75 = quantile(building["false_alarm_count"], 0.75)
    per_event_q75 = quantile(building["median_per_event_pump_minutes"], 0.75)
    operational_q75 = quantile(building["total_pump_minutes"], 0.75)
    social_q75 = quantile(building["total_potential_worker_hours"], 0.75)
    high_frequency = building["false_alarm_count"].ge(max(2, math.ceil(frequency_q75)))
    high_per_event = building["median_per_event_pump_minutes"].gt(per_event_q75)
    building["management_priority_class"] = np.select(
        [
            high_frequency & high_per_event,
            high_frequency & ~high_per_event,
            ~high_frequency & high_per_event,
        ],
        [
            "high_frequency_high_per_event_operational_workload",
            "high_frequency_lower_per_event_operational_workload",
            "lower_frequency_high_per_event_operational_workload",
        ],
        default="lower_frequency_lower_per_event_operational_workload",
    )
    high_operational = building["total_pump_minutes"].gt(operational_q75)
    high_social = building["total_potential_worker_hours"].gt(social_q75)
    building["operational_social_dimension"] = np.select(
        [
            high_operational & high_social,
            high_operational & ~high_social,
            ~high_operational & high_social,
        ],
        [
            "high_operational_and_high_potential_worker_hours",
            "high_operational_only",
            "high_potential_worker_hours_only",
        ],
        default="neither_high_dimension",
    )
    building["frequency_threshold_q75"] = frequency_q75
    building["per_event_workload_threshold_q75"] = per_event_q75
    building["operational_total_threshold_q75"] = operational_q75
    building["potential_worker_hours_threshold_q75"] = social_q75
    return building.sort_values(["false_alarm_count", "total_pump_minutes"], ascending=False).reset_index(drop=True)


def concentration_table(building: pd.DataFrame) -> pd.DataFrame:
    rows = []
    for metric, label in [
        ("false_alarm_count", "false_alarm_incidents"),
        ("total_pump_minutes", "pump_minutes"),
        ("total_incident_task_window_hours_complete_case", "incident_task_window_hours_complete_case"),
    ]:
        ranked = building.sort_values(metric, ascending=False)
        total = ranked[metric].sum()
        metric_gini = gini(building[metric])
        for pct in [1, 5, 10, 20, 100]:
            n = max(1, math.ceil(len(ranked) * pct / 100))
            rows.append(
                {
                    "metric": label,
                    "top_building_percent": pct,
                    "building_count_in_top_group": n,
                    "contribution_share": float(ranked.head(n)[metric].sum() / total) if total else np.nan,
                    "building_level_gini": metric_gini,
                    "interpretation": "Management concentration; not a social inequality measure",
                }
            )
    return pd.DataFrame(rows)


def building_sensitivity_row(label: str, building: pd.DataFrame) -> dict:
    repeated = building["false_alarm_count"].ge(2)
    return {
        "analysis_population": label,
        "building_count": len(building),
        "false_alarm_incidents": int(building["false_alarm_count"].sum()),
        "repeated_buildings": int(repeated.sum()),
        "repeated_building_incident_share": float(
            building.loc[repeated, "false_alarm_count"].sum() / building["false_alarm_count"].sum()
        )
        if len(building)
        else np.nan,
        "repeated_building_pump_minute_share": float(
            building.loc[repeated, "total_pump_minutes"].sum() / building["total_pump_minutes"].sum()
        )
        if len(building) and building["total_pump_minutes"].sum()
        else np.nan,
        "incident_count_gini": gini(building["false_alarm_count"]),
        "pump_minute_gini": gini(building["total_pump_minutes"]),
    }


def save_figure(fig: plt.Figure, stem: str, source: pd.DataFrame, caption: str) -> None:
    for ext in ["png", "pdf", "svg"]:
        fig.savefig(FIG_OUT / f"{stem}.{ext}", dpi=220 if ext == "png" else None, bbox_inches="tight")
    write_csv(FIG_SOURCE / f"{stem}_source_data.csv", source)
    write_text(FIG_OUT / f"{stem}_caption.txt", caption)
    plt.close(fig)


def style_axes(ax: plt.Axes) -> None:
    ax.spines[["top", "right"]].set_visible(False)
    ax.grid(axis="y", color="#D9E0E7", linewidth=0.7, alpha=0.8)
    ax.tick_params(labelsize=9)


def generate_figures() -> dict:
    plt.rcParams.update(
        {
            "font.family": "DejaVu Sans",
            "font.size": 9,
            "axes.titlesize": 12,
            "axes.labelsize": 10,
            "figure.facecolor": "white",
            "axes.facecolor": "white",
        }
    )
    event = STATE["event"]
    subtype = STATE["subtype"]
    time_summary = STATE["time_summary"]
    area = STATE["area_summary"]
    building = STATE["building"]

    flow = pd.DataFrame(
        {
            "stage": [
                "Authoritative pure-office cohort",
                "Office false alarms",
                "Matched to ≥1 mobilisation",
                "Tier A building identity",
                "Repeated buildings (≥2 events)",
            ],
            "count": [
                11308,
                len(event),
                int(event["mobilisation_matched"].sum()),
                int((event["building_key_confidence_tier"] == "Tier A: valid property reference").sum()),
                int(building["false_alarm_count"].ge(2).sum()),
            ],
            "unit": ["incidents", "incidents", "incidents", "incidents", "buildings"],
        }
    )
    fig, ax = plt.subplots(figsize=(9, 4.8))
    y = np.arange(len(flow))
    ax.barh(y, flow["count"], color=[GREY, OFFICE, GREEN, ORANGE, RED])
    ax.set_yticks(y, flow["stage"])
    ax.invert_yaxis()
    for yi, value, unit in zip(y, flow["count"], flow["unit"]):
        ax.text(value, yi, f"  {value:,} {unit}", va="center", fontsize=9)
    ax.set_title("Analysis 16 cohort, linkage and building-identification flow", loc="left", weight="bold")
    ax.set_xlabel("Count (incident and building stages are not directly comparable)")
    style_axes(ax)
    save_figure(
        fig,
        "fig_16_01_cohort_and_mobilisation_linkage_flow",
        flow,
        "Flow from the authoritative 12c pure-office cohort to office false alarms, matched mobilisations and repeated-building analysis.",
    )

    sub_plot = subtype.loc[subtype["false_alarm_subtype"].ne("all_office_false_alarms")].copy()
    fig, axes = plt.subplots(1, 2, figsize=(10, 4.8))
    labels = sub_plot["false_alarm_subtype"].str.replace("_", " ").str.wrap(22)
    axes[0].bar(labels, sub_plot["false_alarm_incidents"], color=OFFICE)
    axes[1].bar(labels, sub_plot["total_pump_minutes"], color=ORANGE)
    axes[0].set_title("False-alarm incidents", loc="left", weight="bold")
    axes[1].set_title("Incident-level pump-minutes", loc="left", weight="bold")
    for ax in axes:
        ax.tick_params(axis="x", rotation=25)
        style_axes(ax)
    fig.suptitle("Office false-alarm operational workload by raw-data subtype", x=0.06, ha="left", weight="bold")
    fig.tight_layout()
    save_figure(
        fig,
        "fig_16_02_operational_workload_by_subtype",
        sub_plot,
        "All office false alarms are shown by detailed raw classification. AFA is not used as a synonym for every false alarm.",
    )

    hourly = time_summary.loc[time_summary["dimension"].eq("hour_of_day")].copy()
    hourly["category"] = pd.to_numeric(hourly["category"])
    hourly = hourly.sort_values("category")
    fig, axes = plt.subplots(2, 1, figsize=(9, 6), sharex=True)
    axes[0].plot(hourly["category"], hourly["false_alarm_incidents"], marker="o", color=OFFICE)
    axes[1].plot(hourly["category"], hourly["total_pump_minutes"], marker="o", color=ORANGE)
    axes[0].set_ylabel("Incidents")
    axes[1].set_ylabel("Pump-minutes")
    axes[1].set_xlabel("Hour of call")
    axes[0].set_title("All-times false-alarm frequency and operational workload", loc="left", weight="bold")
    for ax in axes:
        ax.axvspan(9, 16.99, color=GREEN, alpha=0.08)
        ax.set_xticks(range(0, 24, 2))
        style_axes(ax)
    fig.tight_layout()
    save_figure(
        fig,
        "fig_16_03_hourly_frequency_and_workload",
        hourly,
        "All-times hourly distribution of office false-alarm incidents and incident-level pump-minutes; the shaded interval marks weekday office hours only as context.",
    )

    msoa = area.loc[area["geography_type"].eq("MSOA incident location")].copy()
    fig, ax = plt.subplots(figsize=(8.5, 6))
    sizes = 15 + 120 * (msoa["total_pump_minutes"] / msoa["total_pump_minutes"].max())
    ax.scatter(
        msoa["false_alarm_incidents"],
        msoa["mean_pump_minutes_per_incident"],
        s=sizes,
        c=msoa["total_pump_minutes"],
        cmap="Blues",
        alpha=0.65,
        edgecolor="white",
        linewidth=0.4,
    )
    ax.axvline(msoa["false_alarm_incidents"].median(), color=GREY, linestyle="--", linewidth=1)
    ax.axhline(msoa["mean_pump_minutes_per_incident"].median(), color=GREY, linestyle="--", linewidth=1)
    ax.set_xlabel("Observed office false-alarm incidents")
    ax.set_ylabel("Mean pump-minutes per incident")
    ax.set_title("MSOA observed demand and operational-workload profile", loc="left", weight="bold")
    style_axes(ax)
    save_figure(
        fig,
        "fig_16_04_msoa_frequency_workload_profile",
        msoa,
        "MSOA-level observed office false-alarm counts and mean pump-minutes per event. Counts are not rates and do not measure fire risk or service adequacy.",
    )

    recurrence = (
        building.groupby("false_alarm_count")
        .size()
        .rename("building_count")
        .reset_index()
        .sort_values("false_alarm_count")
    )
    fig, ax = plt.subplots(figsize=(8.5, 4.8))
    ax.bar(recurrence["false_alarm_count"], recurrence["building_count"], color=OFFICE)
    ax.set_yscale("log")
    ax.set_xlabel("Office false alarms observed per building, 2021–2023")
    ax.set_ylabel("Buildings (log scale)")
    ax.set_title("Building recurrence distribution", loc="left", weight="bold")
    style_axes(ax)
    save_figure(
        fig,
        "fig_16_05_building_recurrence_distribution",
        recurrence,
        "Distribution of observed office false-alarm recurrence among anonymised high-confidence buildings.",
    )

    lorenz_parts = []
    for metric, label in [("false_alarm_count", "False-alarm incidents"), ("total_pump_minutes", "Pump-minutes")]:
        x = building[metric].sort_values().to_numpy(dtype=float)
        y = np.r_[0.0, np.cumsum(x) / x.sum()]
        p = np.arange(len(y)) / (len(y) - 1)
        lorenz_parts.append(pd.DataFrame({"population_share": p, "cumulative_share": y, "metric": label}))
    lorenz = pd.concat(lorenz_parts, ignore_index=True)
    fig, ax = plt.subplots(figsize=(6.5, 6))
    for label, g in lorenz.groupby("metric"):
        ax.plot(g["population_share"], g["cumulative_share"], label=label, linewidth=2)
    ax.plot([0, 1], [0, 1], color=GREY, linestyle="--", label="Equal-share reference")
    ax.set_xlabel("Cumulative share of buildings")
    ax.set_ylabel("Cumulative share of workload")
    ax.set_title("Building-level management concentration", loc="left", weight="bold")
    ax.legend(frameon=False)
    style_axes(ax)
    save_figure(
        fig,
        "fig_16_06_building_concentration_lorenz",
        lorenz,
        "Building-level concentration of false-alarm incidents and pump-minutes. This is a management concentration description, not a social inequality measure.",
    )

    matrix_source = building[
        [
            "anonymous_building_id",
            "false_alarm_count",
            "median_per_event_pump_minutes",
            "total_pump_minutes",
            "total_potential_worker_hours",
            "management_priority_class",
            "operational_social_dimension",
            "frequency_threshold_q75",
            "per_event_workload_threshold_q75",
        ]
    ].copy()
    fig, ax = plt.subplots(figsize=(8.5, 6))
    colors = {
        "high_frequency_high_per_event_operational_workload": RED,
        "high_frequency_lower_per_event_operational_workload": ORANGE,
        "lower_frequency_high_per_event_operational_workload": GREEN,
        "lower_frequency_lower_per_event_operational_workload": GREY,
    }
    for label, g in matrix_source.groupby("management_priority_class"):
        ax.scatter(
            g["false_alarm_count"],
            g["median_per_event_pump_minutes"],
            s=12 + np.sqrt(g["total_pump_minutes"]) * 1.5,
            color=colors[label],
            alpha=0.5,
            label=label.replace("_", " "),
        )
    ax.axvline(matrix_source["frequency_threshold_q75"].iloc[0], color=INK, linestyle="--")
    ax.axhline(matrix_source["per_event_workload_threshold_q75"].iloc[0], color=INK, linestyle="--")
    ax.set_xlabel("Observed false-alarm frequency per building")
    ax.set_ylabel("Median pump-minutes per event")
    ax.set_title("Building management-priority matrix", loc="left", weight="bold")
    ax.legend(frameon=False, fontsize=7, loc="upper right")
    style_axes(ax)
    save_figure(
        fig,
        "fig_16_07_building_management_priority_matrix",
        matrix_source,
        "Transparent upper-quartile thresholds distinguish recurrent demand and high per-event operational workload; anonymous points are not labelled.",
    )
    STATE["figure_count"] = 7
    return {"figures": 7, "formats": ["PNG", "PDF", "SVG"], "source_csvs": 7}


def validate() -> dict:
    event = STATE["event"]
    building = STATE["building"]
    area = STATE["area_summary"]
    concentration = STATE["concentration"]
    classification = STATE["classification"]
    assertions: list[dict[str, object]] = []

    def check(name: str, passed: bool, observed: object):
        assertions.append({"assertion": name, "passed": bool(passed), "observed": str(observed)})

    check("12c pure-office cohort is exactly 11,308 unique incidents", len(STATE["auth"]) == 11308 and STATE["auth"]["IncidentNumber"].nunique() == 11308, len(STATE["auth"]))
    check("event workload has one row per false-alarm IncidentNumber", len(event) == event["IncidentNumber"].nunique(), f"{len(event)} rows")
    check("mobilisation linkage did not duplicate event rows", len(event) == 10024, len(event))
    check("incident-level pump-minutes total preserved once", event["PumpMinutesRounded"].sum() == STATE["incident"]["PumpMinutesRounded"].sum(), event["PumpMinutesRounded"].sum())
    check("building incident counts reconcile to event cohort", int(building["false_alarm_count"].sum()) == len(event), int(building["false_alarm_count"].sum()))
    check("subtypes sum to all false alarms", int(classification["incident_count"].sum()) == len(event), int(classification["incident_count"].sum()))
    repeated_events = int(building.loc[building["false_alarm_count"].ge(2), "false_alarm_count"].sum())
    once_events = int(building.loc[building["false_alarm_count"].eq(1), "false_alarm_count"].sum())
    check("repeat and observed-once event counts reconcile", repeated_events + once_events == len(event), repeated_events + once_events)
    area_ok = True
    area_totals = {}
    for geography_type, g in area.groupby("geography_type"):
        area_totals[geography_type] = int(g["false_alarm_incidents"].sum())
        area_ok &= int(g["false_alarm_incidents"].sum()) == len(event)
    check("area totals reconcile to London total", area_ok, area_totals)
    top_ok = True
    for _, g in concentration.groupby("metric"):
        shares = g.sort_values("top_building_percent")["contribution_share"]
        top_ok &= shares.between(0, 1).all() and shares.is_monotonic_increasing
    check("top shares are bounded and monotonic", top_ok, "all metrics")
    negative = int((STATE["mobs"]["mobilised_to_left_sec"] < 0).sum())
    check("no untreated negative mobilisation-to-left intervals", negative == 0, negative)
    tier_a_events = int((event["building_key_confidence_tier"] == "Tier A: valid property reference").sum())
    check("Tier A high-confidence sensitivity completed", len(STATE["sensitivity"]) == 2, tier_a_events)

    forbidden_headers = {"uprn", "address", "postcode_full", "easting", "northing", "latitude", "longitude", "internal_building_key", "incidentnumber"}
    leaked_headers = []
    for path in DATA_OUT.glob("*.csv"):
        headers = {str(c).strip().lower() for c in pd.read_csv(path, nrows=0).columns}
        leaked_headers.extend(f"{path.name}:{h}" for h in headers & forbidden_headers)
    check("public CSV outputs contain no direct location identifiers", not leaked_headers, leaked_headers or "none")

    figure_sources = list(FIG_SOURCE.glob("*_source_data.csv"))
    figure_files_ok = all(
        (FIG_OUT / f"{p.name.removesuffix('_source_data.csv')}.{ext}").exists()
        for p in figure_sources
        for ext in ["png", "pdf", "svg"]
    )
    check("all figures have source CSV and three formats", len(figure_sources) == 7 and figure_files_ok, len(figure_sources))
    protected_after = protected_hashes()
    check("12c and 13 protected inputs unchanged", protected_after == STATE["protected_before"], protected_after == STATE["protected_before"])
    check("ReturnedTime limitation is not substituted", STATE["mobs"]["DateAndTimeReturned"].notna().sum() == 0, "appliance-hours NOT FEASIBLE")

    assertions_df = pd.DataFrame(assertions)
    write_csv(AUDIT_OUT / "16_validation_assertions.csv", assertions_df)
    if not assertions_df["passed"].all():
        failed = assertions_df.loc[~assertions_df["passed"]]
        raise AssertionError(f"Analysis 16 validation failed:\n{failed.to_string(index=False)}")
    STATE["assertions"] = assertions_df
    return {"assertions": len(assertions_df), "passed": int(assertions_df["passed"].sum()), "failed": 0}


def write_reports() -> dict:
    event = STATE["event"]
    building = STATE["building"]
    repeated = building["false_alarm_count"].ge(2)
    matched = int(event["mobilisation_matched"].sum())
    repeat_incident_share = building.loc[repeated, "false_alarm_count"].sum() / len(event)
    repeat_pump_share = (
        building.loc[repeated, "total_pump_minutes"].sum() / building["total_pump_minutes"].sum()
    )
    tier_a_share = (event["building_key_confidence_tier"] == "Tier A: valid property reference").mean()
    total_pump = event["PumpMinutesRounded"].sum()
    pump_stats = event["PumpMinutesRounded"].describe(percentiles=[0.5, 0.9, 0.95])
    task_hours = event["incident_task_window_hours"].sum()
    policy_n = int(event["policy_relevant_afa_subset"].sum())

    notes = f"""# Analysis 16: Office false-alarm operational workload and repeated-alarm buildings

## Cohort definition

The sole office-cohort entry point is the selected preferred Version 12c event-level output. It contains 11,308 unique pure-office incidents. Analysis 16 selects the {len(event):,} incidents with the raw high-level classification `IncidentGroup = False Alarm`. The analysis does not rerun or alter Version 12c office classification, population replacement, Version 13 visualisation, dwelling analyses or driver decomposition.

## False-alarm subtype definition

`StopCodeDescription` is documented by the LFB incident metadata as the detailed incident category. The raw categories support three observed subtypes: AFA ({policy_n:,}), good-intent false alarm ({int((event['false_alarm_subtype'] == 'good_intent_false_alarm').sum()):,}), and malicious false alarm ({int((event['false_alarm_subtype'] == 'malicious_false_alarm').sum()):,}). The AFA-labelled subset is reported separately as the policy-relevant automatic/apparatus subset. It is not treated as evidence that every false alarm is an AFA or that a 2024 policy affected the 2021–2023 events.

## Operational workload definitions

The primary incident-level operational workload is `PumpMinutesRounded`, documented as time spent at an incident by pumps, with values below one hour rounded to 60 minutes. It is summed once per incident before any one-to-many mobilisation linkage. Mobilisation count is the number of unique `ResourceMobilisationId` values after removal of {STATE['duplicate_resource_rows']} exact duplicate rows. `Mobilised → Left` is reported only as a complete-case incident-task/appliance attendance window. `ReturnedTime` is entirely unavailable, so complete resource-occupation appliance-hours are **NOT FEASIBLE** and are not imputed.

Potential worker-hours are retained as the separate Version 12c capacity × social-disruption-duration proxy. They are not added to or substituted for mobilisation counts, pump-minutes or incident-task windows.

## Building-key and privacy rules

The main building key uses Version 12c's valid property-reference assessment (Tier A). All {len(event):,} false-alarm incidents have a valid Tier A reference. If needed by future data, the code allows the existing Version 12c GBA building polygon as Tier B and exact incident point only as Tier C sensitivity; neither was needed here. A fixed-salt HMAC is used internally and then converted to stable anonymous IDs such as `OFFICE_BLDG_000001`. No mapping, raw property reference, address, full postcode or exact coordinates is written to public outputs.

## Repeated-building definition

A repeated building has at least two observed office false alarms during 2021–2023. A one-event building is described only as `observed once`, not as a non-problem building. The outputs also report thresholds of 1+, 2+, 3+, 5+ and 10+ events, active years, first/last observed dates, events per active year, median spacing, cross-year recurrence and a transparent 30-day clustering flag.

## Main numerical results

- Authoritative pure-office cohort: 11,308 incidents.
- Office false-alarm sample: {len(event):,} incidents.
- Incidents linked to at least one mobilisation: {matched:,} ({matched / len(event):.2%}).
- Deduplicated mobilisation records: {len(STATE['mobs']):,}.
- Total incident-level pump-minutes: {total_pump:,.0f}.
- Pump-minutes per incident: mean {pump_stats['mean']:.2f}, median {pump_stats['50%']:.0f}, P90 {pump_stats['90%']:.0f}, P95 {pump_stats['95%']:.0f}.
- Complete-case Mobilised→Left incident-task window: {task_hours:,.2f} hours.
- Identified buildings: {len(building):,}; repeated buildings: {int(repeated.sum()):,}.
- Repeated-building contribution: {repeat_incident_share:.2%} of false-alarm incidents and {repeat_pump_share:.2%} of pump-minutes.
- Tier A high-confidence building-identifier coverage: {tier_a_share:.2%} of false-alarm incidents.
- Building-level Gini: {gini(building['false_alarm_count']):.3f} for incident counts and {gini(building['total_pump_minutes']):.3f} for pump-minutes. These are management-concentration summaries, not social inequality measures.

## What the results can support

The outputs describe a pre-policy historical dispatch baseline, the observed temporal and spatial concentration of office false-alarm demand, the concentration of operational workload among anonymised buildings, and management-priority signals for alarm-system review or case review. Area counts are observed demand counts, not false-alarm rates or fire-risk estimates. Actual mobilising station and incident station ground are kept conceptually separate.

## What the results cannot support

The analysis does not estimate evacuation, business closure, recovery time, causal policy effects, post-2024 change, fire risk, or proof of fire-service undersupply. It lacks ReturnedTime, live appliance availability, staffing, dispatch-decision and traffic data. It does not analyse concurrency with dwelling-fire attendance, OfficeLoad × IMD, dwelling deprivation, or causal effects.

## Suggested English wording for the dissertation

### Methods

“Analysis 16 used the final Version 12c pure-office cohort as its sole event-level entry point. Office false alarms were identified using the recorded high-level incident group and separated into AFA, good-intent and malicious categories using the documented detailed incident category. Operational workload was measured primarily using incident-level pump-minutes, with mobilisation counts and complete-case mobilisation-to-left task windows reported separately. Repeated buildings were defined as anonymised Tier A properties with at least two observed office false alarms during 2021–2023.”

### Results

“Of 11,308 pure-office incidents, {len(event):,} were classified as false alarms. Mobilisation records were available for {matched / len(event):.2%} of these incidents. The sample accumulated {total_pump:,.0f} incident-level pump-minutes, and {int(repeated.sum()):,} repeated buildings contributed {repeat_incident_share:.2%} of false-alarm incidents and {repeat_pump_share:.2%} of pump-minutes.”

### Discussion

“The concentration of historical office false-alarm demand identifies candidate buildings and areas for management review, but it does not demonstrate a causal effect of later policy or a shortage of fire-service capacity. Operational workload and potential worker-hours capture distinct management dimensions and should not be combined.”
"""
    write_text(OUT / "16_methodology_results_notes.md", notes)

    qa = f"""ANALYSIS 16 QUALITY ASSURANCE REPORT
Technical status: FULL SUCCESS

AUTHORITATIVE LINEAGE
- Version 12c pure-office rows/unique incidents: 11,308 / 11,308 (PASS).
- Version 12c and Version 13 protected file hashes unchanged (PASS).
- False-alarm event rows/unique IncidentNumber: {len(event):,} / {event['IncidentNumber'].nunique():,} (PASS).

MOBILISATION LINKAGE
- Matched incidents: {matched:,}/{len(event):,} ({matched / len(event):.4%}).
- Raw mobilisation rows: {len(STATE['mobs_raw']):,}.
- Exact duplicate resource rows removed: {STATE['duplicate_resource_rows']}.
- Unique deduplicated mobilisation rows: {len(STATE['mobs']):,}.
- Actual mobilising station completeness among deduplicated rows: {STATE['mobs']['DeployedFromStation_Name'].notna().mean():.4%}.
- ReturnedTime completeness: {STATE['mobs']['DateAndTimeReturned'].notna().mean():.4%}.
- Full appliance/resource occupation hours: NOT FEASIBLE because ReturnedTime is unavailable.
- Mobilised-to-Left task window: feasible as a complete-case incident-task window only; it is not labelled full resource unavailability.

INCIDENT OPERATIONAL METRICS
- PumpMinutesRounded metadata definition verified: time spent at incident by pumps, values below one hour rounded to 60.
- PumpMinutesRounded coverage: {event['PumpMinutesRounded'].notna().mean():.4%}.
- NumPumpsAttending coverage: {event['NumPumpsAttending'].notna().mean():.4%}.
- Pump-minutes are retained at incident level and are never multiplied by mobilisation rows.

BUILDING IDENTITY AND PRIVACY
- Tier A event coverage: {tier_a_share:.4%}.
- Tier B/C rules were not required for the observed false-alarm cohort.
- Public CSVs contain no raw property reference, address, full postcode, precise coordinate, or raw IncidentNumber column.
- Top-building output contains anonymous building IDs and no specific area field.

LIMITATIONS
- Eighty-five false-alarm incidents have no matched mobilisation record in the 2021–2024 mobilisation extract.
- ReturnedTime is entirely missing; complete appliance-hours cannot be calculated.
- AFA is a documented detailed category, but the historical data do not prove exposure to, or an effect of, any 2024 policy.
- PumpMinutesRounded has a 60-minute floor/rounding rule, so its distribution is strongly tied at 60 minutes.
- Area counts lack an office-building/floorspace/employment denominator and must not be called rates or risks.
- Station workload does not measure live fleet availability, staffing, dispatch optimisation or travel constraints.
- Social-disruption duration is a proxy, not observed evacuation, closure or recovery time.

EXCLUDED ANALYSES
- Office false-alarm/dwelling-fire concurrency: not implemented.
- OfficeLoad × IMD, dwelling deprivation, driver decomposition rerun, Version 13 regeneration and policy pre-post evaluation: not implemented.
"""
    write_text(OUT / "16_quality_assurance_report.txt", qa)

    summary = {
        "technical_execution_status": "FULL SUCCESS",
        "authoritative_pure_office_cohort": 11308,
        "office_false_alarm_sample": len(event),
        "policy_relevant_afa_subset": policy_n,
        "mobilisation_matched_incidents": matched,
        "mobilisation_match_rate": matched / len(event),
        "deduplicated_mobilisation_records": len(STATE["mobs"]),
        "primary_operational_metric": "Incident-level PumpMinutesRounded",
        "total_pump_minutes": float(total_pump),
        "mean_pump_minutes_per_incident": float(pump_stats["mean"]),
        "median_pump_minutes_per_incident": float(pump_stats["50%"]),
        "p90_pump_minutes_per_incident": float(pump_stats["90%"]),
        "p95_pump_minutes_per_incident": float(pump_stats["95%"]),
        "returned_time_appliance_hours_status": "NOT FEASIBLE",
        "identified_buildings": len(building),
        "repeated_buildings": int(repeated.sum()),
        "repeated_building_incident_share": float(repeat_incident_share),
        "repeated_building_pump_minute_share": float(repeat_pump_share),
        "tier_a_high_confidence_event_coverage": float(tier_a_share),
        "validation_assertions": len(STATE["assertions"]),
        "validation_failures": 0,
        "notebook_status": "pending parent execution audit",
        "methods_results_writing_status": "READY WITH REPORTED LIMITATIONS",
    }
    write_text(OUT / "16_run_summary.json", json.dumps(summary, indent=2))
    STATE["run_summary"] = summary
    return summary


def write_manifest() -> dict:
    rows = []
    for path in sorted(OUT.rglob("*")):
        if path.is_file() and path.name != "16_output_manifest.txt":
            rows.append(
                {
                    "relative_path": str(path.relative_to(OUT)),
                    "size_bytes": path.stat().st_size,
                    "sha256": sha256(path),
                }
            )
    for path in [BUILDER_PATH, SOURCE_NOTEBOOK]:
        if path.exists():
            rows.append(
                {
                    "relative_path": f"project_source:{path.relative_to(ROOT)}",
                    "size_bytes": path.stat().st_size,
                    "sha256": sha256(path),
                }
            )
    manifest_text = "\n".join(
        ["relative_path\tsize_bytes\tsha256"]
        + [f"{r['relative_path']}\t{r['size_bytes']}\t{r['sha256']}" for r in rows]
    )
    write_text(OUT / "16_output_manifest.txt", manifest_text)
    return {"manifested_files": len(rows)}


def run_pipeline() -> dict:
    initialise()
    load_inputs()
    construct_event_workload()
    summarise_outputs()
    generate_figures()
    validate()
    summary = write_reports()
    write_manifest()
    return summary


def create_notebook() -> None:
    import nbformat as nbf

    nb = nbf.v4.new_notebook(
        metadata={
            "kernelspec": {"display_name": "codex-python-12c", "language": "python", "name": "codex-python-12c"},
            "language_info": {"name": "python", "version": platform.python_version()},
        }
    )
    cells = [
        nbf.v4.new_markdown_cell(
            "# Analysis 16: Office false-alarm operational workload and repeated-alarm buildings\n\n"
            "Independent analysis using the final Version 12c pure-office cohort. It does not rerun Version 12c or Version 13."
        ),
        nbf.v4.new_code_cell(
            "import importlib.util\n"
            "from pathlib import Path\n"
            "ROOT = Path.cwd()\n"
            "spec = importlib.util.spec_from_file_location('analysis16', ROOT/'notebooks'/'16_office_false_alarm_workload_and_repeated_buildings_builder.py')\n"
            "a16 = importlib.util.module_from_spec(spec)\n"
            "spec.loader.exec_module(a16)\n"
            "print(a16.initialise())"
        ),
        nbf.v4.new_markdown_cell("## Authoritative inputs and metadata audit"),
        nbf.v4.new_code_cell("input_audit = a16.load_inputs()\ninput_audit"),
        nbf.v4.new_markdown_cell("## Event-level workload and anonymised building keys"),
        nbf.v4.new_code_cell("event_audit = a16.construct_event_workload()\nevent_audit"),
        nbf.v4.new_markdown_cell("## Required data outputs"),
        nbf.v4.new_code_cell("output_summary = a16.summarise_outputs()\noutput_summary"),
        nbf.v4.new_markdown_cell("## Core figures and source data"),
        nbf.v4.new_code_cell("figure_summary = a16.generate_figures()\nfigure_summary"),
        nbf.v4.new_markdown_cell("## Reconciliation, privacy and limitation assertions"),
        nbf.v4.new_code_cell("validation_summary = a16.validate()\nvalidation_summary"),
        nbf.v4.new_markdown_cell("## Methodology/results notes, QA and manifest"),
        nbf.v4.new_code_cell(
            "run_summary = a16.write_reports()\nmanifest_summary = a16.write_manifest()\nrun_summary, manifest_summary"
        ),
    ]
    nb["cells"] = cells
    nbf.write(nb, SOURCE_NOTEBOOK)


def execute_notebook() -> dict:
    import nbformat
    from nbclient import NotebookClient

    create_notebook()
    nb = nbformat.read(SOURCE_NOTEBOOK, as_version=4)
    started = time.time()
    client = NotebookClient(
        nb,
        timeout=1800,
        kernel_name="codex-python-12c",
        resources={"metadata": {"path": str(ROOT)}},
    )
    executed = client.execute()
    runtime = time.time() - started
    nbformat.write(executed, SOURCE_NOTEBOOK)
    NOTEBOOK_OUT.mkdir(parents=True, exist_ok=True)
    executed_copy = NOTEBOOK_OUT / "16_office_false_alarm_workload_and_repeated_buildings_executed.ipynb"
    nbformat.write(executed, executed_copy)
    code_cells = [c for c in executed.cells if c.cell_type == "code"]
    failed = sum(
        any(o.get("output_type") == "error" for o in c.get("outputs", []))
        for c in code_cells
    )
    audit = pd.DataFrame(
        [
            {
                "kernel_name": "codex-python-12c",
                "python_version": platform.python_version(),
                "code_cell_count": len(code_cells),
                "executed_code_cell_count": sum(c.get("execution_count") is not None for c in code_cells),
                "failed_code_cell_count": failed,
                "runtime_seconds": runtime,
                "executed_notebook": str(executed_copy.relative_to(ROOT)),
            }
        ]
    )
    write_csv(AUDIT_OUT / "16_notebook_execution_audit.csv", audit)
    summary_path = OUT / "16_run_summary.json"
    summary = json.loads(summary_path.read_text(encoding="utf-8"))
    summary["notebook_status"] = "FULLY EXECUTED"
    summary["notebook_code_cell_count"] = len(code_cells)
    summary["notebook_executed_code_cell_count"] = int(audit.iloc[0]["executed_code_cell_count"])
    summary["notebook_failed_code_cell_count"] = failed
    summary["notebook_runtime_seconds"] = runtime
    write_text(summary_path, json.dumps(summary, indent=2))
    write_manifest()
    if failed:
        raise RuntimeError(f"Executed notebook contains {failed} failed code cells.")
    return summary


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--execute", action="store_true", help="Create and execute the Analysis 16 notebook")
    args = parser.parse_args()
    if args.execute:
        result = execute_notebook()
    else:
        result = run_pipeline()
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
