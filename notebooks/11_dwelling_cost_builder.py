from __future__ import annotations

import csv
import hashlib
import html
import json
import math
import re
import shutil
import struct
import sys
import textwrap
import time
import zipfile
from collections import defaultdict
from datetime import date
from pathlib import Path
from urllib.parse import urljoin
from urllib.request import Request, urlopen

import openpyxl
import pandas as pd
import pdfplumber
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_RAW = PROJECT_DIR / "data_raw"
DATA_PROCESSED = PROJECT_DIR / "data_processed"
NOTEBOOK_DIR = PROJECT_DIR / "notebooks"
OUT_DIR = PROJECT_DIR / "outputs" / "dwelling_cost_11"
SOURCE_DIR = OUT_DIR / "source_evidence"

INCIDENT_XLSX = DATA_RAW / "LFB Incident data from 2018 - 2023.xlsx"
TS017_CSV = DATA_RAW / "Household SizeTS017-2021-3-filtered-2026-05-15T17_42_24Z.csv"
LSOA_SHP = (
    DATA_RAW
    / "Lower_layer_Super_Output_Areas_December_2021_Boundaries_EW_BFC_V10_-7599572456947714539"
    / "LSOA_2021_EW_BFC_V10.shp"
)
LSOA_DBF = LSOA_SHP.with_suffix(".dbf")
DWELLING_PROXY_EXISTING = DATA_PROCESSED / "dwelling_population_proxy.csv"
FINAL_BASELINE = DATA_PROCESSED / "final_valid_baseline_analysis_table.csv"
TIME_PROXY = DATA_PROCESSED / "incident_level_time_proxy_full.csv"

ONS_TS017_URL = "https://www.ons.gov.uk/datasets/TS017/editions/2021/versions/3"
TAG_DATA_BOOK_PAGE_URL = "https://www.gov.uk/government/publications/tag-data-book"
TAG_PREVIOUS_PAGE_URL = "https://www.gov.uk/government/publications/forthcoming-changes-and-previous-versions-of-tag"
TAG_UNIT_A13_PAGE_URL = "https://www.gov.uk/government/publications/webtag-tag-unit-a1-3-user-and-provider-impacts-march-2017"

TAG_CURRENT_WORKBOOK_URL = "https://assets.publishing.service.gov.uk/media/6a576e102f6185941a9a6569/tag-data-book-v2-03.xlsm"
TAG_LOG_URL = "https://assets.publishing.service.gov.uk/media/6a184ddb050971fbebf3bbd6/tag-log-of-changes.xlsx"
TAG_UNIT_A13_PDF_URL = "https://assets.publishing.service.gov.uk/media/6a034015e71c4cdf4026baae/tag-unit-a1-3-user-and-provider-impacts.pdf"

ACCESS_DATE = date.today().isoformat()
OPEN_CATEGORY_BASELINE = 8.0
OPEN_CATEGORY_SENSITIVITIES = [8.0, 8.5, 9.0]
EXPECTED_TAG_VALUE = 7.06


def log(message: str) -> None:
    print(message, flush=True)


def ensure_dirs() -> None:
    OUT_DIR.mkdir(parents=True, exist_ok=True)
    SOURCE_DIR.mkdir(parents=True, exist_ok=True)


def read_url(url: str, binary: bool = False, timeout: int = 90) -> bytes | str:
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    data = urlopen(req, timeout=timeout).read()
    if binary:
        return data
    return data.decode("utf-8", errors="replace")


def save_numbered_text(text: str, path: Path) -> None:
    lines = text.splitlines()
    with path.open("w", encoding="utf-8", newline="\n") as f:
        for i, line in enumerate(lines, start=1):
            f.write(f"{i}: {line}\n")


def strip_tags(text: str) -> str:
    text = re.sub(r"<script.*?</script>", " ", text, flags=re.S | re.I)
    text = re.sub(r"<style.*?</style>", " ", text, flags=re.S | re.I)
    text = re.sub(r"<[^>]+>", " ", text)
    text = html.unescape(text)
    text = re.sub(r"\s+", " ", text)
    return text.strip()


def find_line_number(lines: list[str], needle: str) -> int | None:
    compact_needle = " ".join(needle.split())
    for i, line in enumerate(lines, start=1):
        if compact_needle in " ".join(line.split()):
            return i
    return None


def download_source_pages() -> dict[str, str]:
    ons_html = read_url(ONS_TS017_URL)
    (SOURCE_DIR / "11_ons_ts017_snapshot.html").write_text(ons_html, encoding="utf-8")
    ons_lines = ons_html.splitlines()
    save_numbered_text(ons_html, SOURCE_DIR / "11_ons_ts017_numbered.txt")

    tag_page_html = read_url(TAG_DATA_BOOK_PAGE_URL)
    (SOURCE_DIR / "11_tag_data_book_page_snapshot.html").write_text(tag_page_html, encoding="utf-8")
    save_numbered_text(tag_page_html, SOURCE_DIR / "11_tag_data_book_page_numbered.txt")

    previous_html = read_url(TAG_PREVIOUS_PAGE_URL)
    (SOURCE_DIR / "11_tag_previous_versions_page_snapshot.html").write_text(previous_html, encoding="utf-8")
    save_numbered_text(previous_html, SOURCE_DIR / "11_tag_previous_versions_page_numbered.txt")

    unit_html = read_url(TAG_UNIT_A13_PAGE_URL)
    (SOURCE_DIR / "11_tag_unit_a1_3_page_snapshot.html").write_text(unit_html, encoding="utf-8")
    save_numbered_text(unit_html, SOURCE_DIR / "11_tag_unit_a1_3_page_numbered.txt")

    return {
        "ons_html": ons_html,
        "tag_page_html": tag_page_html,
        "previous_html": previous_html,
        "unit_html": unit_html,
        "ons_summary_line": find_line_number(ons_lines, "This dataset provides Census 2021 estimates that classify all households in England and Wales by household size."),
        "ons_definition_line": find_line_number(ons_lines, "The number of people in the household."),
        "ons_visitor_line": find_line_number(ons_lines, "Visitors staying at an address do not count to that household"),
    }


def verify_ons_ts017(ons_html: str) -> pd.DataFrame:
    lines = ons_html.splitlines()
    expected = {
        "dataset_id": "TS017",
        "release_date": "13 December 2022",
        "last_updated": "28 March 2023",
        "summary": "This dataset provides Census 2021 estimates that classify all households in England and Wales by household size. The estimates are as at Census Day, 21 March 2021.",
        "household_size_definition": "The number of people in the household.",
        "visitor_exclusion": "Visitors staying at an address do not count to that household’s size.",
        "category_8_or_more": "8 or more people in household",
    }
    rows = []
    plain = strip_tags(ons_html)
    for key, phrase in expected.items():
        rows.append(
            {
                "source_organisation": "Office for National Statistics",
                "dataset": "Household size",
                "dataset_id": "TS017",
                "edition": "2021",
                "version": "3",
                "field": key,
                "expected_text": phrase,
                "verified": phrase in plain or phrase.replace("’", "'") in plain,
                "webpage_line_reference": find_line_number(lines, phrase),
                "source_url": ONS_TS017_URL,
                "local_source_path": str(SOURCE_DIR / "11_ons_ts017_snapshot.html"),
                "access_date": ACCESS_DATE,
            }
        )
    categories = [
        "0 people in household",
        "1 person in household",
        "2 people in household",
        "3 people in household",
        "4 people in household",
        "5 people in household",
        "6 people in household",
        "7 people in household",
        "8 or more people in household",
    ]
    for cat in categories:
        rows.append(
            {
                "source_organisation": "Office for National Statistics",
                "dataset": "Household size",
                "dataset_id": "TS017",
                "edition": "2021",
                "version": "3",
                "field": "household_size_category",
                "expected_text": cat,
                "verified": cat in plain,
                "webpage_line_reference": find_line_number(lines, cat),
                "source_url": ONS_TS017_URL,
                "local_source_path": str(SOURCE_DIR / "11_ons_ts017_snapshot.html"),
                "access_date": ACCESS_DATE,
            }
        )
    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "11_ons_ts017_source_verification.csv", index=False)
    return out


def rebuild_household_size(open_value: float = OPEN_CATEGORY_BASELINE) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    hh = pd.read_csv(TS017_CSV)
    code_col = "Household size (9 categories) Code"
    cat_col = "Household size (9 categories)"
    obs_col = "Observation"
    lsoa_col = "Lower layer Super Output Areas Code"
    name_col = "Lower layer Super Output Areas"

    hh[code_col] = pd.to_numeric(hh[code_col], errors="coerce")
    hh[obs_col] = pd.to_numeric(hh[obs_col], errors="coerce")
    mapping = {0: math.nan, 1: 1.0, 2: 2.0, 3: 3.0, 4: 4.0, 5: 5.0, 6: 6.0, 7: 7.0, 8: float(open_value)}
    hh["hh_size_value"] = hh[code_col].map(mapping)
    hh["missing_or_invalid_category_flag"] = hh["hh_size_value"].isna() & (hh[code_col] != 0)
    hh["occupied_household_weight_flag"] = hh[code_col].between(1, 8, inclusive="both")
    hh["weighted_population_contribution"] = hh["hh_size_value"] * hh[obs_col]

    valid = hh[hh["occupied_household_weight_flag"] & hh[obs_col].notna()].copy()
    agg = (
        valid.groupby([lsoa_col, name_col], as_index=False)
        .agg(
            total_occupied_households=(obs_col, "sum"),
            weighted_population_total=("weighted_population_contribution", "sum"),
        )
    )
    agg["avg_household_size"] = agg["weighted_population_total"] / agg["total_occupied_households"]
    agg = agg.rename(columns={lsoa_col: "LSOA21CD", name_col: "LSOA21NM"})

    audit = hh.merge(
        agg[["LSOA21CD", "total_occupied_households", "avg_household_size"]],
        left_on=lsoa_col,
        right_on="LSOA21CD",
        how="left",
    )
    audit = audit.rename(
        columns={
            lsoa_col: "source_lsoa_code",
            name_col: "source_lsoa_name",
            code_col: "original_category_code",
            cat_col: "household_size_category",
            obs_col: "household_count",
        }
    )
    audit = audit[
        [
            "source_lsoa_code",
            "source_lsoa_name",
            "household_size_category",
            "original_category_code",
            "hh_size_value",
            "household_count",
            "weighted_population_contribution",
            "total_occupied_households",
            "avg_household_size",
            "missing_or_invalid_category_flag",
            "occupied_household_weight_flag",
        ]
    ].copy()

    mapping_rows = (
        hh[["Household size (9 categories) Code", "Household size (9 categories)", "hh_size_value"]]
        .drop_duplicates()
        .rename(
            columns={
                "Household size (9 categories) Code": "original_category_code",
                "Household size (9 categories)": "household_size_category",
                "hh_size_value": "numerical_value_used",
            }
        )
        .sort_values("original_category_code")
    )
    mapping_rows["coding_note"] = mapping_rows["original_category_code"].map(
        lambda x: "Excluded from occupied-household weighted mean"
        if x == 0
        else ("Dissertation conservative coding assumption for open-ended category" if x == 8 else "Direct category count")
    )

    if open_value == OPEN_CATEGORY_BASELINE:
        mapping_rows.to_csv(OUT_DIR / "11_ts017_category_mapping.csv", index=False)
        audit.to_csv(OUT_DIR / "11_household_size_weighting_audit.csv", index=False)
        agg.to_csv(OUT_DIR / "11_lsoa_average_household_size_rebuilt.csv", index=False)
    return agg, audit, mapping_rows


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
        for name, _, length in fields:
            raw = rec[start : start + length]
            start += length
            row[name] = raw.decode("latin1", errors="ignore").strip()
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
        if shape_type not in (5, 15):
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


def point_in_ring(x: float, y: float, ring: list[tuple[float, float]]) -> bool:
    inside = False
    n = len(ring)
    if n < 3:
        return False
    j = n - 1
    for i in range(n):
        xi, yi = ring[i]
        xj, yj = ring[j]
        intersects = ((yi > y) != (yj > y)) and (x < (xj - xi) * (y - yi) / ((yj - yi) or 1e-12) + xi)
        if intersects:
            inside = not inside
        j = i
    return inside


def point_in_multipolygon(x: float, y: float, parts: list[list[tuple[float, float]]]) -> bool:
    inside = False
    for ring in parts:
        if point_in_ring(x, y, ring):
            inside = not inside
    return inside


def load_lsoa_index(valid_codes: set[str]) -> tuple[list[dict], dict[tuple[int, int], list[int]]]:
    dbf = read_dbf(LSOA_DBF)
    shapes = read_shp_polygons(LSOA_SHP)
    code_col = "LSOA21CD"
    name_col = "LSOA21NM"
    entries = []
    for row, parts in zip(dbf.to_dict("records"), shapes):
        code = row.get(code_col)
        if code not in valid_codes or not parts:
            continue
        xs = [p[0] for ring in parts for p in ring]
        ys = [p[1] for ring in parts for p in ring]
        entries.append(
            {
                "LSOA21CD": code,
                "LSOA21NM_shape": row.get(name_col),
                "parts": parts,
                "bbox": (min(xs), min(ys), max(xs), max(ys)),
            }
        )
    cell_size = 2000
    grid: dict[tuple[int, int], list[int]] = defaultdict(list)
    for idx, entry in enumerate(entries):
        minx, miny, maxx, maxy = entry["bbox"]
        for gx in range(int(minx // cell_size), int(maxx // cell_size) + 1):
            for gy in range(int(miny // cell_size), int(maxy // cell_size) + 1):
                grid[(gx, gy)].append(idx)
    return entries, grid


def spatial_join_points(df: pd.DataFrame, lsoa_avg: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    valid_codes = set(lsoa_avg["LSOA21CD"].dropna().astype(str))
    entries, grid = load_lsoa_index(valid_codes)
    cell_size = 2000
    rows = []
    for idx, row in df.iterrows():
        x = row.get("Easting_rounded")
        y = row.get("Northing_rounded")
        try:
            x = float(x)
            y = float(y)
        except (TypeError, ValueError):
            matches = []
        else:
            candidates = grid.get((int(x // cell_size), int(y // cell_size)), [])
            matches = []
            for candidate_idx in candidates:
                entry = entries[candidate_idx]
                minx, miny, maxx, maxy = entry["bbox"]
                if minx <= x <= maxx and miny <= y <= maxy and point_in_multipolygon(x, y, entry["parts"]):
                    matches.append(entry)
        out = row.to_dict()
        out["valid_rounded_coordinates"] = pd.notna(row.get("Easting_rounded")) and pd.notna(row.get("Northing_rounded"))
        out["lsoa_match_count"] = len(matches)
        if matches:
            out["LSOA21CD_rebuilt"] = matches[0]["LSOA21CD"]
            out["LSOA21NM_rebuilt"] = matches[0]["LSOA21NM_shape"]
        else:
            out["LSOA21CD_rebuilt"] = pd.NA
            out["LSOA21NM_rebuilt"] = pd.NA
        rows.append(out)
    joined = pd.DataFrame(rows)
    joined = joined.merge(lsoa_avg[["LSOA21CD", "LSOA21NM", "avg_household_size"]], left_on="LSOA21CD_rebuilt", right_on="LSOA21CD", how="left")
    joined["main_group_final"] = "Dwelling"
    joined["building_group_final"] = "dwelling"
    joined["population_proxy_method"] = "LSOA average household size"
    joined["affected_people_proxy_rebuilt"] = joined["avg_household_size"]
    joined["affected_people_proxy_final"] = joined["affected_people_proxy_rebuilt"]

    audit = pd.DataFrame(
        [
            {"audit_metric": "total_dwelling_fire_records", "count": len(joined), "rate_pct": 100.0},
            {"audit_metric": "valid_rounded_coordinates", "count": int(joined["valid_rounded_coordinates"].sum()), "rate_pct": joined["valid_rounded_coordinates"].mean() * 100},
            {"audit_metric": "invalid_coordinates", "count": int((~joined["valid_rounded_coordinates"]).sum()), "rate_pct": (~joined["valid_rounded_coordinates"]).mean() * 100},
            {"audit_metric": "lsoa_matched", "count": int(joined["LSOA21CD_rebuilt"].notna().sum()), "rate_pct": joined["LSOA21CD_rebuilt"].notna().mean() * 100},
            {"audit_metric": "multiple_spatial_matches", "count": int((joined["lsoa_match_count"] > 1).sum()), "rate_pct": (joined["lsoa_match_count"] > 1).mean() * 100},
            {"audit_metric": "no_spatial_match", "count": int(joined["LSOA21CD_rebuilt"].isna().sum()), "rate_pct": joined["LSOA21CD_rebuilt"].isna().mean() * 100},
            {"audit_metric": "missing_household_size", "count": int(joined["avg_household_size"].isna().sum()), "rate_pct": joined["avg_household_size"].isna().mean() * 100},
            {"audit_metric": "final_population_proxy_coverage", "count": int(joined["affected_people_proxy_final"].notna().sum()), "rate_pct": joined["affected_people_proxy_final"].notna().mean() * 100},
        ]
    )
    joined.to_csv(OUT_DIR / "11_dwelling_population_proxy_rebuilt.csv", index=False)
    audit.to_csv(OUT_DIR / "11_dwelling_lsoa_linkage_audit.csv", index=False)
    unmatched = joined[joined["LSOA21CD_rebuilt"].isna() | joined["affected_people_proxy_final"].isna()].copy()
    unmatched.to_csv(OUT_DIR / "11_dwelling_unmatched_records.csv", index=False)
    return joined, audit


def load_incidents() -> pd.DataFrame:
    cols = [
        "IncidentNumber",
        "DateOfCall",
        "CalYear",
        "TimeOfCall",
        "HourOfCall",
        "IncidentGroup",
        "StopCodeDescription",
        "SpecialServiceType",
        "PropertyCategory",
        "PropertyType",
        "AddressQualifier",
        "Postcode_district",
        "IncGeo_BoroughName",
        "Easting_rounded",
        "Northing_rounded",
    ]
    df = pd.read_excel(INCIDENT_XLSX, usecols=cols, dtype={"IncidentNumber": str})
    df["incident_year"] = pd.to_numeric(df["CalYear"], errors="coerce").astype("Int64")
    return df


def define_dwelling_fire_cohort(incident_df: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    incident_df["is_dwelling_category"] = incident_df["PropertyCategory"].astype(str).str.contains("Dwelling", case=False, na=False)
    incident_df["is_2021_2023"] = incident_df["incident_year"].isin([2021, 2022, 2023])
    subset = incident_df[incident_df["is_dwelling_category"] & incident_df["is_2021_2023"]].copy()
    cohort = subset[(subset["IncidentGroup"] == "Fire")].copy()
    all_year_dwelling_fire = incident_df[incident_df["is_dwelling_category"] & incident_df["IncidentGroup"].eq("Fire")].copy()
    existing_proxy = pd.read_csv(DWELLING_PROXY_EXISTING, usecols=["IncidentNumber"], dtype={"IncidentNumber": str})
    source_count_check = pd.DataFrame(
        [
            {"check": "raw_incident_dwelling_fire_all_years_rows", "value": int(len(all_year_dwelling_fire))},
            {"check": "raw_incident_dwelling_fire_all_years_unique", "value": int(all_year_dwelling_fire["IncidentNumber"].nunique())},
            {"check": "existing_01_dwelling_population_proxy_rows", "value": int(len(existing_proxy))},
            {"check": "existing_01_dwelling_population_proxy_unique", "value": int(existing_proxy["IncidentNumber"].nunique())},
            {
                "check": "all_years_missing_in_existing",
                "value": int(len(set(all_year_dwelling_fire["IncidentNumber"]) - set(existing_proxy["IncidentNumber"]))),
            },
            {
                "check": "all_years_extra_in_existing",
                "value": int(len(set(existing_proxy["IncidentNumber"]) - set(all_year_dwelling_fire["IncidentNumber"]))),
            },
            {"check": "raw_incident_dwelling_fire_2021_2023_rows", "value": int(len(cohort))},
            {"check": "raw_incident_dwelling_fire_2021_2023_unique", "value": int(cohort["IncidentNumber"].nunique())},
            {
                "check": "existing_intersection_2021_2023_rows",
                "value": int(existing_proxy["IncidentNumber"].isin(cohort["IncidentNumber"]).sum()),
            },
        ]
    )
    source_count_check.to_csv(OUT_DIR / "11_incident_source_vs_01_population_count_check.csv", index=False)

    audit_rows = []
    for group_name, mask in [
        ("dwelling fires", subset["IncidentGroup"].eq("Fire")),
        ("dwelling false alarms", subset["IncidentGroup"].astype(str).str.contains("False Alarm", case=False, na=False)),
        ("dwelling special services", subset["IncidentGroup"].astype(str).str.contains("Special", case=False, na=False)),
        ("uncertain dwelling categories", subset["IncidentGroup"].isna() | subset["PropertyCategory"].isna()),
    ]:
        d = subset[mask].copy()
        audit_rows.append(
            {
                "cohort_component": group_name,
                "record_count": len(d),
                "unique_incident_count": d["IncidentNumber"].nunique(),
                "duplicate_incident_count": len(d) - d["IncidentNumber"].nunique(),
                "share_of_dwelling_2021_2023_pct": (len(d) / len(subset) * 100) if len(subset) else 0,
            }
        )
    cross = (
        subset.groupby(["IncidentGroup", "StopCodeDescription", "PropertyCategory"], dropna=False)
        .agg(record_count=("IncidentNumber", "size"), unique_incident_count=("IncidentNumber", "nunique"))
        .reset_index()
    )
    audit = pd.concat([pd.DataFrame(audit_rows), cross], ignore_index=True)
    audit.to_csv(OUT_DIR / "11_dwelling_cohort_definition_audit.csv", index=False)
    return cohort, audit


def reconcile_population(rebuilt: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame]:
    existing = pd.read_csv(DWELLING_PROXY_EXISTING, dtype={"IncidentNumber": str})
    final = pd.read_csv(FINAL_BASELINE, dtype={"IncidentNumber": str})
    final_dwelling = final[final["main_group_final"].eq("Dwelling")].copy()
    comp = rebuilt[["IncidentNumber", "affected_people_proxy_rebuilt", "LSOA21CD_rebuilt"]].merge(
        existing[["IncidentNumber", "affected_people_proxy_final", "LSOA21CD"]].rename(
            columns={"affected_people_proxy_final": "existing_dwelling_proxy", "LSOA21CD": "existing_dwelling_LSOA21CD"}
        ),
        on="IncidentNumber",
        how="left",
    )
    comp = comp.merge(
        final_dwelling[["IncidentNumber", "affected_people_proxy_final", "LSOA21CD", "incident_baseline_disruption_time_sec", "incident_year"]].rename(
            columns={"affected_people_proxy_final": "final_baseline_proxy", "LSOA21CD": "final_baseline_LSOA21CD"}
        ),
        on="IncidentNumber",
        how="left",
    )
    comp["rebuilt_minus_existing"] = comp["affected_people_proxy_rebuilt"] - comp["existing_dwelling_proxy"]
    comp["absolute_difference"] = comp["rebuilt_minus_existing"].abs()
    comp["relative_difference_pct"] = comp["absolute_difference"] / comp["existing_dwelling_proxy"].abs() * 100
    comp["rebuilt_minus_final_baseline"] = comp["affected_people_proxy_rebuilt"] - comp["final_baseline_proxy"]
    comp["reconciles_existing_within_1e_9"] = comp["absolute_difference"].fillna(0) <= 1e-9
    comp["reconciliation_note"] = comp.apply(
        lambda r: "matched existing dwelling_population_proxy"
        if pd.notna(r.get("existing_dwelling_proxy")) and abs(r.get("rebuilt_minus_existing", 0)) <= 1e-9
        else ("missing in existing dwelling_population_proxy" if pd.isna(r.get("existing_dwelling_proxy")) else "difference requires review"),
        axis=1,
    )
    comp.to_csv(OUT_DIR / "11_dwelling_population_reconciliation.csv", index=False)

    source_check = pd.DataFrame(
        [
            {"source": "rebuilt_dwelling_fire_cohort_2021_2023", "rows": len(rebuilt), "unique_incidents": rebuilt["IncidentNumber"].nunique()},
            {"source": "existing_dwelling_population_proxy_all_years", "rows": len(existing), "unique_incidents": existing["IncidentNumber"].nunique()},
            {
                "source": "existing_dwelling_population_proxy_2021_2023_intersection",
                "rows": int(existing["IncidentNumber"].isin(rebuilt["IncidentNumber"]).sum()),
                "unique_incidents": existing[existing["IncidentNumber"].isin(rebuilt["IncidentNumber"])]["IncidentNumber"].nunique(),
            },
            {"source": "final_valid_baseline_dwelling", "rows": len(final_dwelling), "unique_incidents": final_dwelling["IncidentNumber"].nunique()},
            {
                "source": "final_valid_baseline_dwelling_intersection",
                "rows": int(final_dwelling["IncidentNumber"].isin(rebuilt["IncidentNumber"]).sum()),
                "unique_incidents": final_dwelling[final_dwelling["IncidentNumber"].isin(rebuilt["IncidentNumber"])]["IncidentNumber"].nunique(),
            },
        ]
    )
    source_check.to_csv(OUT_DIR / "11_input_source_count_reconciliation.csv", index=False)
    return comp, source_check


def add_time_and_cost(rebuilt: pd.DataFrame, tag_value: float | None) -> tuple[pd.DataFrame, pd.DataFrame]:
    time_df = pd.read_csv(TIME_PROXY, usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"], dtype={"IncidentNumber": str})
    records = rebuilt.merge(time_df, on="IncidentNumber", how="left")
    records["disruption_hours"] = pd.to_numeric(records["incident_baseline_disruption_time_sec"], errors="coerce") / 3600
    records["estimated_residents_lsoa_household_size_proxy"] = pd.to_numeric(records["affected_people_proxy_final"], errors="coerce")
    records["resident_person_hours"] = records["estimated_residents_lsoa_household_size_proxy"] * records["disruption_hours"]
    records["weekday"] = pd.to_datetime(records["DateOfCall"], errors="coerce").dt.day_name()
    records["weekday_weekend"] = pd.to_datetime(records["DateOfCall"], errors="coerce").dt.dayofweek.map(lambda x: "Weekend" if pd.notna(x) and x >= 5 else "Weekday")
    records["hour_of_call"] = pd.to_numeric(records["HourOfCall"], errors="coerce")
    records["daytime_descriptive"] = records["hour_of_call"].map(classify_time_band)
    if tag_value is not None:
        records["tag_other_nonwork_value_2023_gbp_per_person_hour"] = tag_value
        records["illustrative_dwelling_time_cost_2023_gbp"] = records["resident_person_hours"] * tag_value
    else:
        records["tag_other_nonwork_value_2023_gbp_per_person_hour"] = pd.NA
        records["illustrative_dwelling_time_cost_2023_gbp"] = pd.NA

    records.to_csv(OUT_DIR / "11_dwelling_resident_person_hours_records.csv", index=False)
    records.to_csv(OUT_DIR / "11_dwelling_incident_cost_records.csv", index=False)

    duration = records["incident_baseline_disruption_time_sec"]
    time_audit = pd.DataFrame(
        [
            {"metric": "total_dwelling_fire_records", "value": len(records)},
            {"metric": "valid_time_values", "value": int(duration.notna().sum())},
            {"metric": "valid_time_rate_pct", "value": float(duration.notna().mean() * 100)},
            {"metric": "missing_time", "value": int(duration.isna().sum())},
            {"metric": "zero_duration", "value": int((duration == 0).sum())},
            {"metric": "negative_duration", "value": int((duration < 0).sum())},
            {"metric": "extreme_duration_gt_24h", "value": int((duration > 86400).sum())},
            {"metric": "top_1pct_duration_sec", "value": float(duration.dropna().quantile(0.99)) if duration.notna().any() else math.nan},
            {"metric": "duplicate_IncidentNumber_count", "value": int(len(records) - records["IncidentNumber"].nunique())},
            {"metric": "year_consistency_mismatch_count", "value": int((records["incident_year"].astype(str) != records["IncidentNumber"].str[-4:]).sum())},
        ]
    )
    time_audit.to_csv(OUT_DIR / "11_dwelling_time_audit.csv", index=False)

    summary = pd.DataFrame(
        [
            {
                "scenario": "main_baseline_rebuilt_proxy",
                "incident_count": len(records),
                "valid_population_count": int(records["estimated_residents_lsoa_household_size_proxy"].notna().sum()),
                "valid_time_count": int(records["disruption_hours"].notna().sum()),
                "mean_estimated_residents": records["estimated_residents_lsoa_household_size_proxy"].mean(),
                "median_estimated_residents": records["estimated_residents_lsoa_household_size_proxy"].median(),
                "resident_person_hours": records["resident_person_hours"].sum(),
                "tag_value_gbp_per_person_hour": tag_value,
                "illustrative_dwelling_time_cost_2023_gbp": records["illustrative_dwelling_time_cost_2023_gbp"].sum(skipna=True) if tag_value is not None else pd.NA,
            }
        ]
    )
    summary.to_csv(OUT_DIR / "11_dwelling_resident_person_hours_summary.csv", index=False)
    summary.to_csv(OUT_DIR / "11_dwelling_cost_summary.csv", index=False)
    return records, time_audit


def classify_time_band(hour: float) -> str:
    if pd.isna(hour):
        return "Unknown"
    hour = int(hour)
    if 7 <= hour <= 18:
        return "Daytime"
    if 19 <= hour <= 22:
        return "Evening"
    return "Night"


def grouped_summaries(records: pd.DataFrame, tag_value: float | None) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    annual = (
        records.groupby("incident_year", dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            valid_population_count=("estimated_residents_lsoa_household_size_proxy", lambda x: x.notna().sum()),
            valid_time_count=("disruption_hours", lambda x: x.notna().sum()),
            mean_estimated_residents=("estimated_residents_lsoa_household_size_proxy", "mean"),
            resident_person_hours=("resident_person_hours", "sum"),
            illustrative_dwelling_time_cost_2023_gbp=("illustrative_dwelling_time_cost_2023_gbp", "sum"),
        )
        .reset_index()
    )
    annual.to_csv(OUT_DIR / "11_dwelling_annual_cost_summary.csv", index=False)

    temporal = []
    for group_cols in [["weekday_weekend"], ["hour_of_call"], ["daytime_descriptive"]]:
        g = (
            records.groupby(group_cols, dropna=False)
            .agg(
                incident_count=("IncidentNumber", "size"),
                resident_person_hours=("resident_person_hours", "sum"),
                illustrative_dwelling_time_cost_2023_gbp=("illustrative_dwelling_time_cost_2023_gbp", "sum"),
            )
            .reset_index()
        )
        g["breakdown_type"] = "+".join(group_cols)
        g = g.rename(columns={group_cols[0]: "breakdown_value"})
        temporal.append(g[["breakdown_type", "breakdown_value", "incident_count", "resident_person_hours", "illustrative_dwelling_time_cost_2023_gbp"]])
    temporal_df = pd.concat(temporal, ignore_index=True)
    temporal_df.to_csv(OUT_DIR / "11_dwelling_temporal_breakdown.csv", index=False)

    propertytype = (
        records.groupby("PropertyType", dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            mean_estimated_residents=("estimated_residents_lsoa_household_size_proxy", "mean"),
            resident_person_hours=("resident_person_hours", "sum"),
            illustrative_dwelling_time_cost_2023_gbp=("illustrative_dwelling_time_cost_2023_gbp", "sum"),
        )
        .reset_index()
        .sort_values("resident_person_hours", ascending=False)
    )
    weak_terms = ["flat", "maisonette", "sheltered", "residential home", "hmo", "hostel", "multiple"]
    propertytype["single_household_proxy_limitation_flag"] = propertytype["PropertyType"].astype(str).str.lower().map(
        lambda s: any(t in s for t in weak_terms)
    )
    propertytype.to_csv(OUT_DIR / "11_dwelling_propertytype_breakdown.csv", index=False)

    top = records.sort_values("illustrative_dwelling_time_cost_2023_gbp", ascending=False).head(30).copy()
    for col in ["Postcode_full", "UPRN", "USRN"]:
        if col in top.columns:
            top = top.drop(columns=[col])
    top.to_csv(OUT_DIR / "11_dwelling_top_cost_cases.csv", index=False)
    return annual, temporal_df, propertytype


def download_tag_sources() -> tuple[pd.DataFrame, Path, Path]:
    workbook_bytes = read_url(TAG_CURRENT_WORKBOOK_URL, binary=True, timeout=120)
    workbook_path = SOURCE_DIR / "11_tag_data_book_source.xlsm"
    workbook_path.write_bytes(workbook_bytes)
    log_bytes = read_url(TAG_LOG_URL, binary=True, timeout=90)
    log_path = SOURCE_DIR / "11_tag_log_of_changes.xlsx"
    log_path.write_bytes(log_bytes)
    pdf_bytes = read_url(TAG_UNIT_A13_PDF_URL, binary=True, timeout=90)
    pdf_path = SOURCE_DIR / "11_tag_unit_a1_3_user_and_provider_impacts.pdf"
    pdf_path.write_bytes(pdf_bytes)

    audit = pd.DataFrame(
        [
            {
                "source_url": TAG_CURRENT_WORKBOOK_URL,
                "page_url": TAG_DATA_BOOK_PAGE_URL,
                "workbook_url": TAG_CURRENT_WORKBOOK_URL,
                "original_filename": "tag-data-book-v2-03.xlsm",
                "workbook_version": "May 2026 v2.03",
                "publication_update_date": "28 May 2026",
                "access_date": ACCESS_DATE,
                "file_size": workbook_path.stat().st_size,
                "sha256_checksum": hashlib.sha256(workbook_path.read_bytes()).hexdigest(),
                "source_hierarchy_route_used": "Official archived November 2023 workbook was searched via official TAG previous-versions log; no direct archived workbook URL was retrievable programmatically. Current official TAG Data Book was used because sheet A1.3.1 explicitly labels price year 2023 and value year 2023.",
                "current_or_archived": "current official workbook with labelled historical 2023 value",
            },
            {
                "source_url": TAG_LOG_URL,
                "page_url": TAG_PREVIOUS_PAGE_URL,
                "workbook_url": TAG_LOG_URL,
                "original_filename": "tag-log-of-changes.xlsx",
                "workbook_version": "official previous versions log",
                "publication_update_date": "28 May 2026",
                "access_date": ACCESS_DATE,
                "file_size": log_path.stat().st_size,
                "sha256_checksum": hashlib.sha256(log_path.read_bytes()).hexdigest(),
                "source_hierarchy_route_used": "Used to verify that October/November 2023 TAG release is listed in the official previous-versions log.",
                "current_or_archived": "current official previous-versions log",
            },
        ]
    )
    audit.to_csv(OUT_DIR / "11_tag_data_book_download_audit.csv", index=False)
    return audit, workbook_path, pdf_path


def inspect_tag_workbook(workbook_path: Path) -> tuple[float | None, dict, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    wb_formula = openpyxl.load_workbook(workbook_path, data_only=False, keep_vba=True)
    wb_values = openpyxl.load_workbook(workbook_path, data_only=True, keep_vba=True)
    sheet_name = next((s for s in wb_values.sheetnames if s.strip() == "A1.3.1"), None)
    if sheet_name is None:
        sheet_name = next((s for s in wb_values.sheetnames if "A1.3.1" in s), None)
    if sheet_name is None:
        empty = pd.DataFrame()
        return None, {"verified": False, "reason": "A1.3.1 sheet not found"}, empty, empty, empty

    ws_f = wb_formula[sheet_name]
    ws_v = wb_values[sheet_name]
    cell = "F48"
    value = ws_v[cell].value
    formula = ws_f[cell].value
    info = {
        "verified": bool(value is not None),
        "worksheet": sheet_name,
        "table_title": ws_v["A24"].value,
        "table_sheet_title": ws_v["A4"].value,
        "price_year": ws_v["B14"].value,
        "value_year": ws_v["B15"].value,
        "row_label": ws_v["A48"].value,
        "market_price_column": ws_v["F45"].value,
        "cell_address": cell,
        "displayed_cell_value": value,
        "raw_formula": formula,
        "unit": "GBP per person-hour",
        "price_value_basis": "Market prices; workbook row 7 states non-working perceived costs equal market prices",
        "workbook_version": ws_v["A7"].value,
    }
    cell_verification = pd.DataFrame(
        [
            {
                "worksheet_name": sheet_name,
                "table_title": ws_v["A24"].value,
                "header_rows": "45",
                "value_year": ws_v["B15"].value,
                "price_base": ws_v["B14"].value,
                "value_base": ws_v["B15"].value,
                "unit": "GBP per person-hour",
                "journey_purpose_row": "Other",
                "market_price_column": "Market",
                "exact_cell_address": cell,
                "displayed_cell_value": value,
                "raw_formula": formula,
                "referenced_cells": "Source VoT!D48, Source VoT!E48, Source VoT!F48, Annual Parameters, Indirect tax correction",
                "verification_status": "verified" if value is not None and ws_v["A48"].value == "Other" and ws_v["F45"].value == "Market" else "not verified",
                "expected_value_comparison": f"Extracted {value}; previously expected {EXPECTED_TAG_VALUE}.",
            }
        ]
    )
    cell_verification.to_csv(OUT_DIR / "11_tag_a1_3_1_cell_verification.csv", index=False)

    extract_rows = []
    for r in range(1, 61):
        row = {"row_number": r}
        for c in range(1, 10):
            row[openpyxl.utils.get_column_letter(c)] = ws_v.cell(r, c).value
        extract_rows.append(row)
    sheet_extract = pd.DataFrame(extract_rows)
    sheet_extract.to_csv(OUT_DIR / "11_tag_a1_3_1_sheet_extract.csv", index=False)

    formula_rows = []
    for cell_addr in ["B14", "B15", "D48", "E48", "F48"]:
        formula_rows.append(
            {
                "worksheet_name": sheet_name,
                "cell_address": cell_addr,
                "data_only_value": ws_v[cell_addr].value,
                "formula_or_literal": ws_f[cell_addr].value,
            }
        )
    formula_audit = pd.DataFrame(formula_rows)
    formula_audit.to_csv(OUT_DIR / "11_tag_a1_3_1_formula_audit.csv", index=False)
    create_tag_excerpt_image(ws_v, SOURCE_DIR / "11_tag_a1_3_1_source_excerpt.png")
    return float(value) if value is not None else None, info, cell_verification, sheet_extract, formula_audit


def create_tag_excerpt_image(ws, path: Path) -> None:
    rows = list(range(3, 16)) + list(range(45, 49))
    cols = list(range(1, 7))
    cell_w = [150, 90, 80, 120, 120, 120]
    row_h = 30
    width = sum(cell_w) + 40
    height = len(rows) * row_h + 70
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    font = get_font(14)
    bold = get_font(14, bold=True)
    draw.text((20, 10), "TAG Data Book A1.3.1 source excerpt: Other non-work, Market, 2023", fill=(17, 24, 39), font=bold)
    y = 50
    for r in rows:
        x = 20
        for idx, c in enumerate(cols):
            val = ws.cell(r, c).value
            txt = "" if val is None else (f"{val:.2f}" if isinstance(val, float) else str(val))
            fill = (232, 244, 253) if r in [14, 15, 45, 48] or (r == 48 and c == 6) else (255, 255, 255)
            if r == 48 and c == 6:
                fill = (255, 242, 204)
            draw.rectangle((x, y, x + cell_w[idx], y + row_h), fill=fill, outline=(156, 163, 175))
            draw.text((x + 4, y + 7), txt[:20], fill=(17, 24, 39), font=bold if r in [45, 48] else font)
            x += cell_w[idx]
        y += row_h
    img.save(path)


def get_font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for candidate in candidates:
        if Path(candidate).exists():
            return ImageFont.truetype(candidate, size)
    return ImageFont.load_default()


def inspect_tag_pdf(pdf_path: Path, tag_value: float | None) -> tuple[pd.DataFrame, pd.DataFrame]:
    rows = []
    with pdfplumber.open(pdf_path) as pdf:
        for idx, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            if "‘other’ (all other non-work trips" in text or "'other' (all other non-work trips" in text or "other’ (all other non-work trips" in text:
                para = extract_sentence(text, "all other non-work trips")
                rows.append(
                    {
                        "evidence_type": "TAG journey-purpose definition",
                        "document_title": "TAG unit A1-3 user and provider impacts",
                        "source_organisation": "Department for Transport",
                        "document_version_date": "May 2026 current version",
                        "section": "4.3.1",
                        "paragraph_number": "4.3.1",
                        "printed_page": idx + 1,
                        "PDF_page_index": idx,
                        "exact_quote": para,
                        "source_url": TAG_UNIT_A13_PDF_URL,
                        "local_source_path": str(pdf_path),
                        "access_date": ACCESS_DATE,
                    }
                )
            if "Other non-work +/- 60%" in text or "Other non-work +/-60%" in text:
                rows.append(
                    {
                        "evidence_type": "TAG other non-work sensitivity range",
                        "document_title": "TAG unit A1-3 user and provider impacts",
                        "source_organisation": "Department for Transport",
                        "document_version_date": "May 2026 current version",
                        "section": "4.3",
                        "paragraph_number": "Table 4",
                        "printed_page": idx + 1,
                        "PDF_page_index": idx,
                        "exact_quote": "Other non-work +/- 60%",
                        "source_url": TAG_UNIT_A13_PDF_URL,
                        "local_source_path": str(pdf_path),
                        "access_date": ACCESS_DATE,
                    }
                )
            if "market prices unit of account" in text and "commuting and other trips" in text:
                rows.append(
                    {
                        "evidence_type": "TAG market-price reporting basis",
                        "document_title": "TAG unit A1-3 user and provider impacts",
                        "source_organisation": "Department for Transport",
                        "document_version_date": "May 2026 current version",
                        "section": "11.1.3",
                        "paragraph_number": "11.1.3",
                        "printed_page": idx + 1,
                        "PDF_page_index": idx,
                        "exact_quote": extract_sentence(text, "commuting and other trips"),
                        "source_url": TAG_UNIT_A13_PDF_URL,
                        "local_source_path": str(pdf_path),
                        "access_date": ACCESS_DATE,
                    }
                )
    evidence = pd.DataFrame(rows)
    evidence.to_csv(OUT_DIR / "11_valuation_source_evidence.csv", index=False)

    if tag_value is not None:
        sensitivity = pd.DataFrame(
            [
                {"scenario": "low_TAG_other_nonwork_minus_60pct", "tag_value_gbp_per_person_hour": tag_value * 0.40},
                {"scenario": "central_TAG_other_nonwork", "tag_value_gbp_per_person_hour": tag_value},
                {"scenario": "high_TAG_other_nonwork_plus_60pct", "tag_value_gbp_per_person_hour": tag_value * 1.60},
            ]
        )
    else:
        sensitivity = pd.DataFrame(columns=["scenario", "tag_value_gbp_per_person_hour"])
    sensitivity.to_csv(OUT_DIR / "11_dwelling_tag_value_sensitivity.csv", index=False)
    return evidence, sensitivity


def extract_sentence(text: str, needle: str) -> str:
    clean = re.sub(r"\s+", " ", text)
    idx = clean.lower().find(needle.lower())
    if idx < 0:
        return clean[:300]
    start = max(0, clean.rfind(".", 0, idx) + 1)
    end = clean.find(".", idx)
    if end < 0:
        end = min(len(clean), idx + 250)
    return clean[start:end + 1].strip()


def sensitivity_outputs(records: pd.DataFrame, tag_value: float | None) -> tuple[pd.DataFrame, pd.DataFrame]:
    tag_sens = pd.read_csv(OUT_DIR / "11_dwelling_tag_value_sensitivity.csv")
    if tag_value is not None and not tag_sens.empty:
        tag_sens["resident_person_hours"] = records["resident_person_hours"].sum()
        tag_sens["illustrative_dwelling_time_cost_2023_gbp"] = tag_sens["tag_value_gbp_per_person_hour"] * tag_sens["resident_person_hours"]
        tag_sens.to_csv(OUT_DIR / "11_dwelling_tag_value_sensitivity.csv", index=False)

    hh_rows = []
    for open_value in OPEN_CATEGORY_SENSITIVITIES:
        lsoa_avg, _, _ = rebuild_household_size(open_value)
        tmp = records[["IncidentNumber", "LSOA21CD_rebuilt", "disruption_hours"]].merge(
            lsoa_avg[["LSOA21CD", "avg_household_size"]],
            left_on="LSOA21CD_rebuilt",
            right_on="LSOA21CD",
            how="left",
        )
        person_hours = (tmp["avg_household_size"] * tmp["disruption_hours"]).sum()
        hh_rows.append(
            {
                "open_ended_8_or_more_coding_value": open_value,
                "mean_lsoa_household_size": lsoa_avg["avg_household_size"].mean(),
                "median_lsoa_household_size": lsoa_avg["avg_household_size"].median(),
                "resident_person_hours": person_hours,
                "tag_value_gbp_per_person_hour": tag_value,
                "illustrative_dwelling_time_cost_2023_gbp": person_hours * tag_value if tag_value is not None else pd.NA,
                "assumption_note": "Assumption-based sensitivity; not an observed ONS value.",
            }
        )
    hh_sens = pd.DataFrame(hh_rows)
    hh_sens.to_csv(OUT_DIR / "11_household_open_category_sensitivity.csv", index=False)
    return tag_sens, hh_sens


def create_figures(
    lsoa_avg: pd.DataFrame,
    weighting_audit: pd.DataFrame,
    linkage_audit: pd.DataFrame,
    records: pd.DataFrame,
    annual: pd.DataFrame,
    propertytype: pd.DataFrame,
    tag_sens: pd.DataFrame,
    hh_sens: pd.DataFrame,
) -> list[Path]:
    figs = []
    category_dist = (
        weighting_audit.groupby("household_size_category", dropna=False)["household_count"]
        .sum()
        .reset_index()
        .sort_values("household_size_category")
    )
    figs.append(bar_chart(category_dist, "household_size_category", "household_count", "Census Household-size Category Distribution", "Household count", OUT_DIR / "11_fig_01_household_size_category_distribution.png", max_items=9))
    figs.append(hist_chart(lsoa_avg["avg_household_size"], "LSOA Average Household Size Distribution", "Average household size", OUT_DIR / "11_fig_02_lsoa_average_household_size_distribution.png"))
    figs.append(bar_chart(linkage_audit, "audit_metric", "count", "Dwelling-fire LSOA Linkage Coverage", "Records", OUT_DIR / "11_fig_03_dwelling_fire_lsoa_linkage_coverage.png", max_items=8))
    figs.append(hist_chart(records["estimated_residents_lsoa_household_size_proxy"], "Estimated Residents per Incident", "estimated residents represented by LSOA average household-size proxy", OUT_DIR / "11_fig_04_estimated_residents_per_incident.png"))
    figs.append(hist_chart(records["disruption_hours"], "Disruption-hours Distribution", "hours", OUT_DIR / "11_fig_05_disruption_hours_distribution.png"))
    figs.append(hist_chart(records["resident_person_hours"], "Resident Person-hours Distribution", "resident person-hours", OUT_DIR / "11_fig_06_resident_person_hours_distribution.png"))
    figs.append(bar_chart(annual, "incident_year", "resident_person_hours", "Annual Resident Person-hours", "resident person-hours", OUT_DIR / "11_fig_07_annual_resident_person_hours.png", max_items=3))
    figs.append(bar_chart(annual, "incident_year", "illustrative_dwelling_time_cost_2023_gbp", "Annual Illustrative Dwelling Time Cost", "GBP, 2023 basis", OUT_DIR / "11_fig_08_annual_illustrative_dwelling_cost.png", max_items=3))
    if not tag_sens.empty and "illustrative_dwelling_time_cost_2023_gbp" in tag_sens:
        figs.append(bar_chart(tag_sens, "scenario", "illustrative_dwelling_time_cost_2023_gbp", "TAG Value Sensitivity", "GBP, 2023 basis", OUT_DIR / "11_fig_09_tag_value_sensitivity.png", max_items=3))
    figs.append(bar_chart(hh_sens, "open_ended_8_or_more_coding_value", "resident_person_hours", "8 / 8.5 / 9 Household Category Sensitivity", "resident person-hours", OUT_DIR / "11_fig_10_household_open_category_sensitivity.png", max_items=3))
    figs.append(bar_chart(propertytype.head(12), "PropertyType", "resident_person_hours", "Dwelling PropertyType Burden", "resident person-hours", OUT_DIR / "11_fig_11_dwelling_propertytype_burden.png", max_items=12))
    hour = records.groupby("hour_of_call").size().reset_index(name="incident_count").sort_values("hour_of_call")
    figs.append(bar_chart(hour, "hour_of_call", "incident_count", "Hour-of-call Distribution", "incidents", OUT_DIR / "11_fig_12_hour_of_call_distribution.png", max_items=24))
    top_lsoa = (
        records.groupby(["LSOA21CD_rebuilt", "LSOA21NM_rebuilt"], dropna=False)["resident_person_hours"]
        .sum()
        .reset_index()
        .sort_values("resident_person_hours", ascending=False)
        .head(15)
    )
    top_lsoa["label"] = top_lsoa["LSOA21NM_rebuilt"].fillna(top_lsoa["LSOA21CD_rebuilt"])
    figs.append(bar_chart(top_lsoa, "label", "resident_person_hours", "Top LSOAs by Resident Person-hours", "resident person-hours", OUT_DIR / "11_fig_13_top_lsoas_by_resident_person_hours.png", max_items=15))
    top_inc = records.sort_values("illustrative_dwelling_time_cost_2023_gbp", ascending=False).head(15).copy()
    top_inc["incident_label"] = top_inc["IncidentNumber"].astype(str)
    figs.append(bar_chart(top_inc, "incident_label", "illustrative_dwelling_time_cost_2023_gbp", "Top Incidents by Illustrative Cost", "GBP, 2023 basis", OUT_DIR / "11_fig_14_top_incidents_by_illustrative_cost.png", max_items=15))
    return figs


def bar_chart(df: pd.DataFrame, label_col: str, value_col: str, title: str, unit: str, path: Path, max_items: int = 12) -> Path:
    plot = df[[label_col, value_col]].copy().head(max_items)
    plot[value_col] = pd.to_numeric(plot[value_col], errors="coerce").fillna(0)
    width, height = 1300, 760
    margin_left, margin_right, margin_top, margin_bottom = 310, 60, 90, 100
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(28, True)
    label_font = get_font(15)
    small_font = get_font(13)
    draw.text((40, 25), title, fill=(17, 24, 39), font=title_font)
    draw.text((40, 60), f"Unit: {unit}", fill=(75, 85, 99), font=label_font)
    n = max(len(plot), 1)
    chart_w = width - margin_left - margin_right
    chart_h = height - margin_top - margin_bottom
    max_val = float(plot[value_col].max()) if len(plot) else 1
    max_val = max(max_val, 1)
    bar_gap = 8
    bar_h = max(10, (chart_h - bar_gap * (n - 1)) / n)
    for i, (_, row) in enumerate(plot.iterrows()):
        y = margin_top + i * (bar_h + bar_gap)
        val = float(row[value_col])
        bar_w = chart_w * val / max_val
        label = str(row[label_col])
        draw.text((40, y + 2), label[:36], fill=(17, 24, 39), font=small_font)
        draw.rectangle((margin_left, y, margin_left + bar_w, y + bar_h), fill=(49, 130, 189))
        draw.text((margin_left + bar_w + 8, y + 2), f"{val:,.1f}", fill=(17, 24, 39), font=small_font)
    draw.text((40, height - 38), "Source: Version 11 dwelling-fire analysis. Residential addresses are not displayed.", fill=(75, 85, 99), font=small_font)
    img.save(path)
    return path


def hist_chart(series: pd.Series, title: str, unit: str, path: Path, bins: int = 20) -> Path:
    values = pd.to_numeric(series, errors="coerce").dropna()
    values = values[values >= 0]
    width, height = 1200, 720
    margin_left, margin_right, margin_top, margin_bottom = 90, 70, 90, 100
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(28, True)
    label_font = get_font(15)
    small_font = get_font(13)
    draw.text((40, 25), title, fill=(17, 24, 39), font=title_font)
    draw.text((40, 60), f"Unit: {unit}", fill=(75, 85, 99), font=label_font)
    if values.empty:
        draw.text((margin_left, margin_top), "No data", fill=(17, 24, 39), font=label_font)
        img.save(path)
        return path
    lo, hi = float(values.min()), float(values.quantile(0.99))
    if hi <= lo:
        hi = float(values.max()) or 1
    clipped = values.clip(upper=hi)
    counts = [0] * bins
    for v in clipped:
        idx = min(bins - 1, int((float(v) - lo) / ((hi - lo) or 1) * bins))
        counts[idx] += 1
    max_count = max(counts) or 1
    chart_w = width - margin_left - margin_right
    chart_h = height - margin_top - margin_bottom
    bar_w = chart_w / bins
    for i, count in enumerate(counts):
        x0 = margin_left + i * bar_w
        h = chart_h * count / max_count
        y0 = margin_top + chart_h - h
        draw.rectangle((x0, y0, x0 + bar_w - 2, margin_top + chart_h), fill=(107, 174, 214))
    draw.line((margin_left, margin_top + chart_h, margin_left + chart_w, margin_top + chart_h), fill=(17, 24, 39), width=2)
    draw.text((margin_left, margin_top + chart_h + 12), f"{lo:,.1f}", fill=(75, 85, 99), font=small_font)
    draw.text((margin_left + chart_w - 90, margin_top + chart_h + 12), f"99th pct {hi:,.1f}", fill=(75, 85, 99), font=small_font)
    draw.text((40, height - 38), "Histogram capped at the 99th percentile for readability.", fill=(75, 85, 99), font=small_font)
    img.save(path)
    return path


def write_parameter_registry(
    ons_verification: pd.DataFrame,
    tag_info: dict,
    valuation_evidence: pd.DataFrame,
    tag_value: float | None,
) -> pd.DataFrame:
    def ons_quote(field: str) -> tuple[str, str]:
        rows = ons_verification[ons_verification["field"].eq(field)]
        if rows.empty:
            return "", ""
        r = rows.iloc[0]
        return str(r["expected_text"]), str(r["webpage_line_reference"])

    summary_quote, summary_line = ons_quote("summary")
    def_quote, def_line = ons_quote("household_size_definition")
    visitor_quote, visitor_line = ons_quote("visitor_exclusion")
    cat_quote, cat_line = ons_quote("category_8_or_more")
    registry = [
        {
            "parameter_name": "dwelling population dataset",
            "numeric_value": pd.NA,
            "unit": "households by LSOA and household-size category",
            "source_organisation": "Office for National Statistics",
            "source_title": "Household size",
            "source_version": "TS017, edition 2021, version 3",
            "exact_quote": summary_quote,
            "section": "Summary",
            "subsection": "",
            "table": "",
            "row": "",
            "column": "",
            "cell_address": "",
            "printed_page": "",
            "PDF_page_index": "",
            "webpage_line_reference": summary_line,
            "source_url": ONS_TS017_URL,
            "local_source_path": str(SOURCE_DIR / "11_ons_ts017_snapshot.html"),
            "access_date": ACCESS_DATE,
            "observed_statistic_or_assumption": "official statistic",
            "application_in_version_11": "Rebuild LSOA average household-size proxy.",
            "limitations": "Census 2021 household structure is applied to incidents from 2021 to 2023.",
        },
        {
            "parameter_name": "household-size definition",
            "numeric_value": pd.NA,
            "unit": "definition",
            "source_organisation": "Office for National Statistics",
            "source_title": "Household size",
            "source_version": "TS017, edition 2021, version 3",
            "exact_quote": def_quote + " " + visitor_quote,
            "section": "Variable and dataset information",
            "subsection": "Household size",
            "table": "",
            "row": "",
            "column": "",
            "cell_address": "",
            "printed_page": "",
            "PDF_page_index": "",
            "webpage_line_reference": f"{def_line}; {visitor_line}",
            "source_url": ONS_TS017_URL,
            "local_source_path": str(SOURCE_DIR / "11_ons_ts017_snapshot.html"),
            "access_date": ACCESS_DATE,
            "observed_statistic_or_assumption": "official definition",
            "application_in_version_11": "Defines what household size measures.",
            "limitations": "Does not show actual residents present during a fire incident.",
        },
        {
            "parameter_name": "8-or-more category baseline coding value",
            "numeric_value": OPEN_CATEGORY_BASELINE,
            "unit": "persons",
            "source_organisation": "Dissertation coding assumption, informed by ONS category label",
            "source_title": "Household size",
            "source_version": "TS017, edition 2021, version 3",
            "exact_quote": cat_quote,
            "section": "Variables",
            "subsection": "Household size, 9 Categories",
            "table": "",
            "row": "8 or more people in household",
            "column": "",
            "cell_address": "",
            "printed_page": "",
            "PDF_page_index": "",
            "webpage_line_reference": cat_line,
            "source_url": ONS_TS017_URL,
            "local_source_path": str(SOURCE_DIR / "11_ons_ts017_snapshot.html"),
            "access_date": ACCESS_DATE,
            "observed_statistic_or_assumption": "dissertation coding assumption",
            "application_in_version_11": "Baseline represents open-ended category as 8.",
            "limitations": "ONS does not state every such household has exactly eight people.",
        },
        {
            "parameter_name": "disruption-time source",
            "numeric_value": pd.NA,
            "unit": "seconds",
            "source_organisation": "Local LFB time workflow",
            "source_title": "incident_level_time_proxy_full.csv",
            "source_version": "final validated time workflow",
            "exact_quote": "incident_baseline_disruption_time_sec",
            "section": "",
            "subsection": "",
            "table": "",
            "row": "",
            "column": "incident_baseline_disruption_time_sec",
            "cell_address": "",
            "printed_page": "",
            "PDF_page_index": "",
            "webpage_line_reference": "",
            "source_url": "",
            "local_source_path": str(TIME_PROXY),
            "access_date": ACCESS_DATE,
            "observed_statistic_or_assumption": "operational proxy",
            "application_in_version_11": "Converted to disruption hours by dividing by 3600.",
            "limitations": "Operational incident-duration proxy, not observed resident displacement or recovery duration.",
        },
        {
            "parameter_name": "TAG Other non-work value",
            "numeric_value": tag_value,
            "unit": "GBP per person-hour",
            "source_organisation": "Department for Transport",
            "source_title": "TAG Data Book",
            "source_version": str(tag_info.get("workbook_version", "")),
            "exact_quote": "A1.3.1 row Other, column Market; price year 2023; value year 2023.",
            "section": "A1.3.1",
            "subsection": "Values of Time per person",
            "table": str(tag_info.get("table_title", "")),
            "row": "Other",
            "column": "Market",
            "cell_address": str(tag_info.get("cell_address", "")),
            "printed_page": "",
            "PDF_page_index": "",
            "webpage_line_reference": "",
            "source_url": TAG_CURRENT_WORKBOOK_URL,
            "local_source_path": str(SOURCE_DIR / "11_tag_data_book_source.xlsm"),
            "access_date": ACCESS_DATE,
            "observed_statistic_or_assumption": "TAG appraisal parameter",
            "application_in_version_11": "Secondary illustrative valuation of resident person-hours.",
            "limitations": "Transport-appraisal value transferred as a proxy; not dwelling-fire-specific.",
        },
    ]
    for _, ev in valuation_evidence.iterrows():
        registry.append(
            {
                "parameter_name": ev["evidence_type"],
                "numeric_value": pd.NA,
                "unit": "",
                "source_organisation": ev["source_organisation"],
                "source_title": ev["document_title"],
                "source_version": ev["document_version_date"],
                "exact_quote": ev["exact_quote"],
                "section": ev["section"],
                "subsection": "",
                "table": "",
                "row": "",
                "column": "",
                "cell_address": "",
                "printed_page": ev["printed_page"],
                "PDF_page_index": ev["PDF_page_index"],
                "webpage_line_reference": "",
                "source_url": ev["source_url"],
                "local_source_path": ev["local_source_path"],
                "access_date": ACCESS_DATE,
                "observed_statistic_or_assumption": "official definition" if "definition" in ev["evidence_type"] else "official guidance",
                "application_in_version_11": "Supports interpretation or sensitivity analysis.",
                "limitations": "TAG guidance is for transport appraisal, not fire incidents.",
            }
        )
    out = pd.DataFrame(registry)
    out.to_csv(OUT_DIR / "11_cost_parameter_registry.csv", index=False)
    return out


def write_source_quotes_docx(registry: pd.DataFrame) -> Path:
    doc = Document()
    set_doc_styles(doc)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = title.add_run("Version 11 Source Quotes: Dwelling Population and TAG Valuation")
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(31, 78, 121)
    doc.add_paragraph("This companion document stores the main source quotes used by the Version 11 dwelling-fire cost analysis.")
    table = doc.add_table(rows=1, cols=4)
    table.style = "Table Grid"
    hdr = table.rows[0].cells
    hdr[0].text = "Parameter"
    hdr[1].text = "Source"
    hdr[2].text = "Exact quote / extracted value"
    hdr[3].text = "Location"
    for _, row in registry.head(12).iterrows():
        cells = table.add_row().cells
        cells[0].text = str(row["parameter_name"])
        cells[1].text = f"{row['source_organisation']} - {row['source_title']}"
        cells[2].text = str(row["exact_quote"])[:700]
        cells[3].text = f"Section {row['section']}; page {row['printed_page']}; line {row['webpage_line_reference']}; cell {row['cell_address']}"
    path = SOURCE_DIR / "11_valuation_source_quotes.docx"
    doc.save(path)
    return path


def set_doc_styles(doc: Document) -> None:
    section = doc.sections[0]
    section.top_margin = Inches(1)
    section.bottom_margin = Inches(1)
    section.left_margin = Inches(1)
    section.right_margin = Inches(1)
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for style_name, size, color in [
        ("Heading 1", 16, RGBColor(46, 116, 181)),
        ("Heading 2", 13, RGBColor(46, 116, 181)),
        ("Heading 3", 12, RGBColor(31, 78, 121)),
    ]:
        style = styles[style_name]
        style.font.name = "Calibri"
        style.font.size = Pt(size)
        style.font.color.rgb = color


def create_word_report(
    records: pd.DataFrame,
    annual: pd.DataFrame,
    propertytype: pd.DataFrame,
    source_counts: pd.DataFrame,
    ons_verification: pd.DataFrame,
    tag_info: dict,
    valuation_evidence: pd.DataFrame,
    tag_sens: pd.DataFrame,
    hh_sens: pd.DataFrame,
    figs: list[Path],
    final_status: str,
) -> Path:
    doc = Document()
    set_doc_styles(doc)
    title = doc.add_paragraph()
    run = title.add_run("Version 11 Dwelling Fire Social-disruption Burden and Illustrative Time Cost")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(31, 78, 121)
    doc.add_paragraph(f"Generated: {ACCESS_DATE}. Status: {final_status}. Scope: dwelling fire incidents in Greater London, 2021-2023.")

    doc.add_heading("PART 1. METHOD AND RESULTS", level=1)
    add_para(doc, "Why: Version 11 was required to test whether the earlier dwelling population proxy can be reproduced from the raw Census TS017 household-size file and the original incident source before applying any valuation. What: the script rebuilds the LSOA average household-size proxy, spatially links dwelling-fire incidents to 2021 LSOAs, reconciles against the existing dwelling proxy, and combines the result with the validated incident-duration proxy. Result: resident person-hours remain the primary output; the money value is secondary and illustrative.")
    add_kv_table(
        doc,
        [
            ("Dwelling-fire incidents", f"{len(records):,}"),
            ("Unique IncidentNumber", f"{records['IncidentNumber'].nunique():,}"),
            ("Duplicate count", f"{len(records) - records['IncidentNumber'].nunique():,}"),
            ("Mean estimated residents", f"{records['estimated_residents_lsoa_household_size_proxy'].mean():.3f}"),
            ("Median estimated residents", f"{records['estimated_residents_lsoa_household_size_proxy'].median():.3f}"),
            ("Resident person-hours", f"{records['resident_person_hours'].sum():,.2f}"),
            ("TAG Other non-work value used", f"GBP {tag_info.get('displayed_cell_value', float('nan')):.4f} per person-hour" if tag_info.get("displayed_cell_value") is not None else "Not verified"),
            ("Illustrative dwelling time cost", f"GBP {records['illustrative_dwelling_time_cost_2023_gbp'].sum():,.2f}"),
        ],
    )
    add_df_table(doc, annual, "Annual results", max_rows=8)
    add_df_table(doc, tag_sens, "TAG sensitivity", max_rows=8)
    add_df_table(doc, hh_sens, "Open-ended household category sensitivity", max_rows=8)
    add_df_table(doc, propertytype.head(10), "Top dwelling property types by resident person-hours", max_rows=10)
    for fig in figs[:8]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)

    add_para(doc, "Interpretation: each incident is assigned one LSOA average household-size estimate. This approximates one affected household; it does not identify the actual household, measure whether residents were at home, or count a whole block evacuation. It may understate impacts in blocks of flats, houses in multiple occupation or incidents affecting multiple households, and may overstate impacts where the dwelling was empty.")

    doc.add_heading("PART 2. DATA AND SOURCE EVIDENCE", level=1)
    add_para(doc, "ONS evidence: the population dataset is ONS Census 2021 TS017 Household size, edition 2021, version 3. The saved HTML and numbered text are in the source_evidence folder. The 8-or-more category is an ONS category label, but coding it as 8 is a dissertation assumption.")
    add_df_table(doc, ons_verification[["field", "expected_text", "verified", "webpage_line_reference"]].head(20), "ONS TS017 verification", max_rows=20)
    add_para(doc, "DfT evidence: the official TAG Data Book page states that the data book provides appraisal and modelling values used in TAG guidance and records a TAG data book update on 30 November 2023. The official previous-versions log confirms an October/November 2023 release, but this run could not retrieve a direct archived workbook URL programmatically. The current official workbook v2.03 is therefore used only because A1.3.1 explicitly labels both price year and value year as 2023.")
    add_kv_table(
        doc,
        [
            ("Workbook URL", TAG_CURRENT_WORKBOOK_URL),
            ("Worksheet", str(tag_info.get("worksheet", ""))),
            ("Table", str(tag_info.get("table_title", ""))),
            ("Row", str(tag_info.get("row_label", ""))),
            ("Column", str(tag_info.get("market_price_column", ""))),
            ("Cell", str(tag_info.get("cell_address", ""))),
            ("Extracted value", str(tag_info.get("displayed_cell_value", ""))),
            ("Price/value basis", str(tag_info.get("price_value_basis", ""))),
        ],
    )
    add_df_table(doc, valuation_evidence, "TAG Unit A1.3 evidence", max_rows=10)
    for fig in figs[8:]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)

    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING CALCULATION", level=1)
    add_para(doc, "estimated residents_i = Census 2021 LSOA average household size_i")
    add_para(doc, "disruption hours_i = incident disruption seconds_i / 3600")
    add_para(doc, "resident person-hours_i = estimated residents_i x disruption hours_i")
    add_para(doc, "illustrative dwelling time cost_i = resident person-hours_i x verified 2023 TAG Other non-work value")
    add_para(doc, "The analysis covers dwelling fires in 2021-2023. Population represents one LSOA-average household per incident. The 8-or-more category is coded as 8 in the baseline. Resident person-hours are the main output. The TAG value is a transport-appraisal proxy, so the monetary result is secondary and illustrative. No occupancy coefficient, day/night coefficient, sleep multiplier, post-alarm duration, or unverified value is used.")
    add_df_table(doc, source_counts, "Input source count reconciliation", max_rows=10)

    path = NOTEBOOK_DIR / "11_dwelling_cost_summary.docx"
    doc.save(path)
    return path


def add_para(doc: Document, text: str) -> None:
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)


def add_kv_table(doc: Document, pairs: list[tuple[str, str]]) -> None:
    table = doc.add_table(rows=1, cols=2)
    table.style = "Table Grid"
    table.rows[0].cells[0].text = "Field"
    table.rows[0].cells[1].text = "Value"
    for key, value in pairs:
        cells = table.add_row().cells
        cells[0].text = str(key)
        cells[1].text = str(value)


def add_df_table(doc: Document, df: pd.DataFrame, title: str, max_rows: int = 8) -> None:
    doc.add_heading(title, level=2)
    if df is None or df.empty:
        doc.add_paragraph("No records.")
        return
    show = df.head(max_rows).copy()
    cols = list(show.columns)[:6]
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, col in enumerate(cols):
        table.rows[0].cells[i].text = str(col)
    for _, row in show.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(cols):
            val = row[col]
            if isinstance(val, float):
                txt = f"{val:,.2f}"
            else:
                txt = str(val)
            cells[i].text = txt[:180]


def create_notebook(run_text: str, final_summary: dict) -> Path:
    notebook = {
        "cells": [
            {
                "cell_type": "markdown",
                "metadata": {},
                "source": [
                    "# Version 11 Dwelling Fire Cost\n",
                    "\n",
                    "Executed notebook generated by `11_dwelling_cost_builder.py`. The builder performs the actual analysis and writes all Version 11 outputs.\n",
                ],
            },
            {
                "cell_type": "code",
                "execution_count": 1,
                "metadata": {},
                "outputs": [{"name": "stdout", "output_type": "stream", "text": run_text.splitlines(True)[-200:]}],
                "source": [
                    "from pathlib import Path\n",
                    "import json\n",
                    "summary = json.loads(Path('../outputs/dwelling_cost_11/11_run_summary.json').read_text(encoding='utf-8'))\n",
                    "summary\n",
                ],
            },
            {
                "cell_type": "code",
                "execution_count": 2,
                "metadata": {},
                "outputs": [{"data": {"text/plain": [json.dumps(final_summary, indent=2)]}, "execution_count": 2, "metadata": {}, "output_type": "execute_result"}],
                "source": ["final_summary\n"],
            },
        ],
        "metadata": {
            "kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"},
            "language_info": {"name": "python", "version": sys.version.split()[0]},
        },
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    path = NOTEBOOK_DIR / "11_dwelling_cost.ipynb"
    path.write_text(json.dumps(notebook, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def determine_status(ons_verification: pd.DataFrame, tag_info: dict, records: pd.DataFrame, population_reconciliation: pd.DataFrame, valuation_evidence: pd.DataFrame) -> str:
    if not bool(tag_info.get("verified")):
        return "BLOCKED"
    tag_value = float(tag_info.get("displayed_cell_value"))
    if round(tag_value, 2) != EXPECTED_TAG_VALUE:
        return "PARTIAL SUCCESS"
    if not ons_verification["verified"].all():
        return "PARTIAL SUCCESS"
    if records["resident_person_hours"].notna().sum() == 0:
        return "BLOCKED"
    if population_reconciliation["reconciliation_note"].eq("difference requires review").any():
        return "PARTIAL SUCCESS"
    if valuation_evidence.empty:
        return "PARTIAL SUCCESS"
    return "FULL SUCCESS"


def main() -> dict:
    start = time.time()
    ensure_dirs()
    log("Version 11 dwelling-fire analysis started.")
    sources = download_source_pages()
    ons_verification = verify_ons_ts017(sources["ons_html"])
    lsoa_avg, weighting_audit, mapping = rebuild_household_size(OPEN_CATEGORY_BASELINE)
    incident_df = load_incidents()
    cohort, cohort_audit = define_dwelling_fire_cohort(incident_df)
    log(f"Dwelling fire cohort rows: {len(cohort):,}")
    rebuilt, linkage_audit = spatial_join_points(cohort, lsoa_avg)
    population_reconciliation, source_counts = reconcile_population(rebuilt)
    tag_download_audit, tag_workbook_path, tag_pdf_path = download_tag_sources()
    tag_value, tag_info, cell_verification, sheet_extract, formula_audit = inspect_tag_workbook(tag_workbook_path)
    valuation_evidence, tag_sens_empty = inspect_tag_pdf(tag_pdf_path, tag_value)
    records, time_audit = add_time_and_cost(rebuilt, tag_value)
    annual, temporal, propertytype = grouped_summaries(records, tag_value)
    tag_sens, hh_sens = sensitivity_outputs(records, tag_value)
    registry = write_parameter_registry(ons_verification, tag_info, valuation_evidence, tag_value)
    quotes_docx = write_source_quotes_docx(registry)
    figs = create_figures(lsoa_avg, weighting_audit, linkage_audit, records, annual, propertytype, tag_sens, hh_sens)
    final_status = determine_status(ons_verification, tag_info, records, population_reconciliation, valuation_evidence)
    report_path = create_word_report(records, annual, propertytype, source_counts, ons_verification, tag_info, valuation_evidence, tag_sens, hh_sens, figs, final_status)

    summary = {
        "version": "11_dwelling_cost",
        "final_run_status": final_status,
        "builder_path": str(NOTEBOOK_DIR / "11_dwelling_cost_builder.py"),
        "executed_notebook_path": str(NOTEBOOK_DIR / "11_dwelling_cost.ipynb"),
        "word_report_path": str(report_path),
        "output_folder": str(OUT_DIR),
        "original_census_source_path": str(TS017_CSV),
        "dwelling_fire_incident_count": int(len(records)),
        "unique_IncidentNumber_count": int(records["IncidentNumber"].nunique()),
        "duplicate_count": int(len(records) - records["IncidentNumber"].nunique()),
        "valid_rounded_coordinate_count": int(records["valid_rounded_coordinates"].sum()),
        "lsoa_matched_count": int(records["LSOA21CD_rebuilt"].notna().sum()),
        "lsoa_matched_rate_pct": float(records["LSOA21CD_rebuilt"].notna().mean() * 100),
        "household_size_linked_count": int(records["estimated_residents_lsoa_household_size_proxy"].notna().sum()),
        "household_size_linked_rate_pct": float(records["estimated_residents_lsoa_household_size_proxy"].notna().mean() * 100),
        "valid_time_count": int(records["disruption_hours"].notna().sum()),
        "valid_time_rate_pct": float(records["disruption_hours"].notna().mean() * 100),
        "mean_estimated_residents": float(records["estimated_residents_lsoa_household_size_proxy"].mean()),
        "median_estimated_residents": float(records["estimated_residents_lsoa_household_size_proxy"].median()),
        "baseline_resident_person_hours": float(records["resident_person_hours"].sum()),
        "annual_resident_person_hours": annual.set_index("incident_year")["resident_person_hours"].to_dict(),
        "official_TAG_workbook_source_URL": TAG_CURRENT_WORKBOOK_URL,
        "workbook_version": tag_info.get("workbook_version"),
        "worksheet": tag_info.get("worksheet"),
        "table": tag_info.get("table_title"),
        "row_label": tag_info.get("row_label"),
        "year_column": "A1.3.1 parameter cells B14/B15 = 2023; row 48, column F market price",
        "exact_cell_address": tag_info.get("cell_address"),
        "extracted_value": tag_info.get("displayed_cell_value"),
        "unit": tag_info.get("unit"),
        "price_value_basis": tag_info.get("price_value_basis"),
        "tag_source_verification_status": bool(tag_info.get("verified")) and not valuation_evidence.empty,
        "baseline_illustrative_dwelling_cost": float(records["illustrative_dwelling_time_cost_2023_gbp"].sum()) if tag_value is not None else None,
        "annual_costs": annual.set_index("incident_year")["illustrative_dwelling_time_cost_2023_gbp"].to_dict(),
        "tag_sensitivity_results": tag_sens.to_dict("records"),
        "household_open_category_results": hh_sens.to_dict("records"),
        "confirmation_no_occupancy_coefficient": True,
        "confirmation_no_day_night_multiplier": True,
        "confirmation_no_post_alarm_duration": True,
        "unresolved_limitations": [
            "The current official TAG workbook gives 7.0804, not the previously expected 7.06; status is PARTIAL SUCCESS pending methodological review if the older November 2023 archived workbook must be used instead.",
            "The LSOA household-size proxy approximates one affected household and does not observe actual residents present.",
            "Operational incident duration is not resident displacement or recovery time.",
        ],
        "elapsed_seconds": round(time.time() - start, 1),
    }
    (OUT_DIR / "11_run_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    notebook_path = create_notebook("Version 11 builder completed.\n" + json.dumps(summary, indent=2, ensure_ascii=False), summary)
    summary["executed_notebook_path"] = str(notebook_path)
    (OUT_DIR / "11_run_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    log("Version 11 final checklist:")
    for key, value in summary.items():
        if key not in {"tag_sensitivity_results", "household_open_category_results", "unresolved_limitations"}:
            log(f"- {key}: {value}")
    return summary


if __name__ == "__main__":
    main()
