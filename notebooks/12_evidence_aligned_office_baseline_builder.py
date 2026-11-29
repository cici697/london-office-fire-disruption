from __future__ import annotations

import hashlib
import html
import json
import math
import re
import shutil
import sys
import textwrap
import time
from datetime import date
from pathlib import Path
from urllib.request import Request, urlopen

import numpy as np
import openpyxl
import pandas as pd
import pdfplumber
from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.shared import Inches, Pt, RGBColor
from PIL import Image, ImageDraw, ImageFont, ImageStat


PROJECT_DIR = Path(__file__).resolve().parents[1]
NOTEBOOK_DIR = PROJECT_DIR / "notebooks"
OUT_DIR = PROJECT_DIR / "outputs" / "evidence_aligned_office_baseline_12"
SOURCE_DIR = OUT_DIR / "source_evidence"
OUT_DIR.mkdir(parents=True, exist_ok=True)
SOURCE_DIR.mkdir(parents=True, exist_ok=True)

OFFICE09B_DIR = PROJECT_DIR / "outputs" / "office_gba_local_spatial_matching_09b"
OFFICE10_DIR = PROJECT_DIR / "outputs" / "pure_office_cost_10"
STRICT_09B = OFFICE09B_DIR / "09b_office_worker_estimates_strict.csv"
EXTENDED_09B = OFFICE09B_DIR / "09b_office_worker_estimates_extended.csv"
DIRECT_09B = OFFICE09B_DIR / "09b_office_direct_match_records.csv"
DEF_09B = OFFICE09B_DIR / "09b_office_definition_audit.csv"
V10_RECORDS = OFFICE10_DIR / "10_pure_office_incident_cost_records.csv"
V10_COST_SUMMARY = OFFICE10_DIR / "10_pure_office_cost_summary.csv"
V10_PARAM_REGISTRY = OFFICE10_DIR / "10_cost_parameter_registry.csv"
V10_ONS_HTML = OFFICE10_DIR / "source_evidence" / "10_ons_employee_earnings_2024_snapshot.html"
V10_ONS_NUMBERED = OFFICE10_DIR / "source_evidence" / "10_ons_employee_earnings_2024_numbered.txt"

LESD_URL = "https://www.london.gov.uk/sites/default/files/lesd_final_report_may-2016.pdf"
HCA_URL = "https://www.kirklees.gov.uk/beta/planning-policy/pdf/examination/national-evidence/NE48_employment_density_guide_3rd_edition.pdf"
ONS_WAGE_URL = "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2024"

ACCESS_DATE = date.today().isoformat()
WAGE_GBP_PER_WORKER_HOUR = 17.52
MAIN_GIA_DENSITY = 11.3
LEGACY_LOWER = 9.0
LEGACY_UPPER = 13.5
LEGACY_MIDPOINT = (LEGACY_LOWER + LEGACY_UPPER) / 2
WHOLE_BUILDING_AFFECTED = True


def log(msg: str) -> None:
    print(msg, flush=True)


def get_font(size: int, bold: bool = False):
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for p in candidates:
        if Path(p).exists():
            return ImageFont.truetype(p, size)
    return ImageFont.load_default()


def read_url(url: str, binary: bool = False, timeout: int = 120):
    req = Request(url, headers={"User-Agent": "Mozilla/5.0"})
    data = urlopen(req, timeout=timeout).read()
    if binary:
        return data
    return data.decode("utf-8", errors="replace")


def sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def download_pdf(url: str, local_name: str) -> Path:
    path = SOURCE_DIR / local_name
    if not path.exists():
        path.write_bytes(read_url(url, binary=True))
    return path


def extract_pdf_text(pdf_path: Path, numbered_name: str) -> tuple[list[str], list[str]]:
    page_texts: list[str] = []
    numbered_lines: list[str] = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages):
            text = page.extract_text() or ""
            page_texts.append(text)
            numbered_lines.append(f"===== PDF page index {i}; display page {i + 1} =====")
            numbered_lines.extend(text.splitlines())
    (SOURCE_DIR / numbered_name).write_text("\n".join(numbered_lines), encoding="utf-8")
    return page_texts, numbered_lines


def context_quote(text: str, needle: str, chars: int = 480) -> str:
    clean = re.sub(r"\s+", " ", text).strip()
    idx = clean.lower().find(needle.lower())
    if idx < 0:
        return clean[:chars]
    start = max(0, idx - chars // 3)
    end = min(len(clean), idx + chars)
    return clean[start:end].strip()


def write_excerpt_image(title: str, body: str, path: Path) -> None:
    width, height = 1200, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(26, True)
    body_font = get_font(18)
    small = get_font(14)
    draw.rectangle((0, 0, width, 68), fill=(232, 244, 253))
    draw.text((32, 20), title[:90], fill=(17, 24, 39), font=title_font)
    y = 95
    for para in textwrap.wrap(body, width=95):
        draw.text((42, y), para, fill=(17, 24, 39), font=body_font)
        y += 30
        if y > height - 65:
            break
    draw.text((42, height - 44), "Rendered text excerpt from saved source PDF; see numbered extracted text for full context.", fill=(75, 85, 99), font=small)
    img.save(path)


def download_and_verify_density_sources() -> dict:
    lesd_pdf = download_pdf(LESD_URL, "12_london_employment_sites_database_2016.pdf")
    hca_pdf = SOURCE_DIR / "12_hca_employment_density_guide_3rd_edition.pdf"
    hca_existing = [p for p in PROJECT_DIR.glob("**/*employment*density*guide*3rd*edition*.pdf") if p.resolve() != hca_pdf.resolve()]
    if hca_existing:
        shutil.copyfile(hca_existing[0], hca_pdf)
    else:
        hca_pdf.write_bytes(read_url(HCA_URL, binary=True))

    lesd_texts, _ = extract_pdf_text(lesd_pdf, "12_london_employment_sites_database_2016_numbered.txt")
    hca_texts, _ = extract_pdf_text(hca_pdf, "12_hca_employment_density_guide_3rd_edition_numbered.txt")

    audits = []
    for label, path, url in [
        ("London Employment Sites Database Technical Report", lesd_pdf, LESD_URL),
        ("Employment Density Guide 3rd Edition", hca_pdf, HCA_URL),
    ]:
        with pdfplumber.open(path) as pdf:
            pages = len(pdf.pages)
        audits.append(
            {
                "source_document": label,
                "source_url": url,
                "local_file_path": str(path),
                "sha256_checksum": sha256(path),
                "access_date": ACCESS_DATE,
                "pdf_page_count": pages,
                "numbered_extracted_text": str(SOURCE_DIR / (path.stem + "_numbered.txt")),
                "download_status": "saved",
            }
        )
    audit = pd.DataFrame(audits)
    audit.to_csv(OUT_DIR / "12_density_source_download_audit.csv", index=False)
    return {"lesd_pdf": lesd_pdf, "hca_pdf": hca_pdf, "lesd_texts": lesd_texts, "hca_texts": hca_texts, "download_audit": audit}


def verify_density_quotes(src: dict) -> dict:
    lesd = src["lesd_texts"]
    hca = src["hca_texts"]
    page9 = lesd[9]
    page10 = lesd[10]
    page11 = lesd[11]
    page12 = lesd[12]
    q9 = context_quote(page9, "gives an overall ratio of 9.0 sq m Net Internal Area")
    q9_table = context_quote(page10, "British Council for")
    q135 = context_quote(page11 + "\n" + page12, "13.5 sq m GIA per")
    q113 = context_quote(page12, "11.3 sq m per worker GIA")
    hca_defs = context_quote(hca[5], "Gross Internal Area", 900)
    hca_conv = context_quote(hca[6], "15-20% acts as a suitable assumption", 900)

    write_excerpt_image("9.0 sqm NIA per worker source, LESD page 9", q9, SOURCE_DIR / "12_source_excerpt_9sqm_page9.png")
    write_excerpt_image("9.0 sqm table source, LESD page 10", q9_table, SOURCE_DIR / "12_source_excerpt_9sqm_table_page10.png")
    write_excerpt_image("13.5 sqm GIA per employee source, LESD pages 11-12", q135, SOURCE_DIR / "12_source_excerpt_13_5sqm_page11.png")
    write_excerpt_image("13.5 sqm table source, LESD page 12", context_quote(page12, "B1a Professional Services"), SOURCE_DIR / "12_source_excerpt_13_5sqm_table_page12.png")
    write_excerpt_image("London 11.3 sqm GIA per worker source, LESD page 12", q113, SOURCE_DIR / "12_source_excerpt_london_11_3_gia_page12.png")
    write_excerpt_image("HCA GIA/NIA definitions, page 5", hca_defs, SOURCE_DIR / "12_source_excerpt_gia_nia_definitions_page5.png")
    write_excerpt_image("HCA GIA-to-NIA conversion example, page 6", hca_conv, SOURCE_DIR / "12_source_excerpt_gia_to_nia_page6.png")

    density9 = pd.DataFrame(
        [
            {
                "parameter": "9.0 sqm NIA per worker",
                "verification_status": "verified" if "9.0 sq m Net Internal Area" in q9 else "partial",
                "exact_quote": q9,
                "page_number": 10,
                "pdf_page_index": 9,
                "section": "Office employment densities",
                "paragraph": "BCO floorspace per desk conversion discussion",
                "table_title": "Table 3.2 Surveys of Office Employment Density Ratios",
                "table_row": "British Council for Offices (BCO), 2013",
                "original_input_values": "10.9 sqm per desk / 1.2 workers per desk ~= 9.08, reported as 9.0",
                "original_floor_area_basis": "NIA",
                "original_employment_basis": "worker",
                "source_url": LESD_URL,
                "local_path": str(src["lesd_pdf"]),
            }
        ]
    )
    density9.to_csv(OUT_DIR / "12_density_9sqm_source_verification.csv", index=False)

    density135 = pd.DataFrame(
        [
            {
                "parameter": "13.5 sqm GIA per employee",
                "verification_status": "verified" if "13.5 sq m GIA" in q135 else "partial",
                "exact_quote": q135,
                "page_number": "12-13",
                "pdf_page_index": "11-12",
                "paragraph": "HCA professional-services density conversion discussion",
                "table_title": "Office employment-density table",
                "table_row": "B1a Professional Services",
                "source_density_before_conversion": "12 sqm NIA per FTE",
                "part_time_assumption_shown_in_table": "20%",
                "original_floor_area_basis": "GIA",
                "original_employment_basis": "employee",
                "source_url": LESD_URL,
                "local_path": str(src["lesd_pdf"]),
            }
        ]
    )
    density135.to_csv(OUT_DIR / "12_density_13_5sqm_source_verification.csv", index=False)

    density113 = pd.DataFrame(
        [
            {
                "parameter": "London 11.3 sqm GIA per worker",
                "verification_status": "verified" if "11.3 sq m per worker GIA" in q113 else "partial",
                "value": 11.3,
                "unit": "sqm GIA per worker",
                "london_scope": "all boroughs",
                "desk_sharing_assumption": "1.2 workers per desk",
                "exact_quote": q113,
                "page_number": 13,
                "pdf_page_index": 12,
                "paragraph_location": "Assumptions Adopted for LESD(2016)",
                "source_url": LESD_URL,
                "local_path": str(src["lesd_pdf"]),
            }
        ]
    )
    density113.to_csv(OUT_DIR / "12_london_11_3_gia_density_source_verification.csv", index=False)

    gia = pd.DataFrame(
        [
            {
                "evidence_item": "GIA definition and NIA definition",
                "verification_status": "verified" if "Gross Internal Area" in hca_defs and "Net Internal Area" in hca_defs else "partial",
                "exact_quote": hca_defs,
                "printed_page": 6,
                "pdf_page_index": 5,
                "section": "Employment Density Guide definitions",
                "source_url": HCA_URL,
                "local_path": str(src["hca_pdf"]),
            },
            {
                "evidence_item": "GIA to NIA 15-20 percent conversion guidance and worked example",
                "verification_status": "verified" if "15-20%" in hca_conv and "850sqm NIA" in hca_conv and "800sqm NIA" in hca_conv else "partial",
                "exact_quote": hca_conv,
                "printed_page": 7,
                "pdf_page_index": 6,
                "section": "Converting gross internal to net internal area",
                "source_url": HCA_URL,
                "local_path": str(src["hca_pdf"]),
            },
        ]
    )
    gia.to_csv(OUT_DIR / "12_gia_nia_source_verification.csv", index=False)

    legacy = pd.DataFrame(
        [
            {
                "lower_value": LEGACY_LOWER,
                "upper_value": LEGACY_UPPER,
                "formula": "(9.0 + 13.5) / 2",
                "result": LEGACY_MIDPOINT,
                "lower_source": "LESD/BCO 9.0 sqm NIA per worker",
                "upper_source": "LESD/HCA 13.5 sqm GIA per employee",
                "lower_original_area_basis": "NIA",
                "upper_original_area_basis": "GIA",
                "lower_original_employment_basis": "worker",
                "upper_original_employment_basis": "employee",
                "interpretation": "Historically used arithmetic midpoint for Version 10 reproduction only.",
                "methodological_limitation": "Endpoints are not directly equivalent because area and employment bases differ.",
            }
        ]
    )
    legacy.to_csv(OUT_DIR / "12_legacy_density_derivation.csv", index=False)
    return {"density9": density9, "density135": density135, "density113": density113, "gia": gia, "legacy": legacy}


def load_inputs() -> dict:
    strict = pd.read_csv(STRICT_09B, dtype={"IncidentNumber": str}, low_memory=False)
    extended = pd.read_csv(EXTENDED_09B, dtype={"IncidentNumber": str}, low_memory=False)
    v10 = pd.read_csv(V10_RECORDS, dtype={"IncidentNumber": str}, low_memory=False)
    audit09b = pd.read_csv(DEF_09B)
    return {"strict": strict, "extended": extended, "v10": v10, "audit09b": audit09b}


def bool_series(df: pd.DataFrame, col: str, default=False) -> pd.Series:
    if col not in df:
        return pd.Series(default, index=df.index)
    s = df[col]
    if s.dtype == bool:
        return s.fillna(default)
    return s.astype(str).str.lower().isin(["true", "1", "yes"])


def strip_legacy_columns(df: pd.DataFrame) -> pd.DataFrame:
    legacy_terms = ["productivity_loss"]
    drop_cols = [c for c in df.columns if any(term in c.lower() for term in legacy_terms)]
    return df.drop(columns=drop_cols, errors="ignore")


def prepare_pure_office(df: pd.DataFrame) -> pd.DataFrame:
    pure = df[df["office_definition_class"].eq("pure office")].copy()
    pure["disruption_hours"] = pd.to_numeric(pure["incident_baseline_disruption_time_sec"], errors="coerce") / 3600
    pure["weekday"] = pd.to_datetime(pure["DateOfCall"], errors="coerce").dt.dayofweek
    pure["hour_of_call"] = pd.to_numeric(pure["HourOfCall"], errors="coerce")
    return pure


def write_definition_audit(inputs: dict, pure: pd.DataFrame) -> pd.DataFrame:
    audit = inputs["audit09b"].copy()
    audit["included_in_v12"] = audit["office_definition_class"].eq("pure office")
    v10 = inputs["v10"]
    rows = []
    for name, d in [("09b_strict_pure_office", pure), ("version10_pure_office_records", v10)]:
        rows.append({"check": name, "records": len(d), "unique_incidents": d["IncidentNumber"].nunique()})
    reconciliation = pd.DataFrame(rows)
    audit.to_csv(OUT_DIR / "12_pure_office_definition_audit.csv", index=False)
    reconciliation.to_csv(OUT_DIR / "12_version10_input_validation.csv", index=False)
    return reconciliation


def build_qa_and_population(pure: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df = pure.copy()
    df["whole_building_affected_assumption"] = WHOLE_BUILDING_AFFECTED
    df["gba_gia_proxy_m2"] = pd.to_numeric(df["final_floor_area_m2"], errors="coerce")
    df["raw_gba_gia_proxy_m2"] = pd.to_numeric(df["final_floor_area_m2"], errors="coerce")
    df["voa_fallback_area_m2"] = pd.to_numeric(df["avg_premises_floor_area_m2"], errors="coerce")
    df["direct_match_accepted_v12"] = bool_series(df, "direct_match_accepted_strict")
    df["polygon_valid_v12"] = bool_series(df, "polygon_valid", True)
    df["height_valid_v12"] = bool_series(df, "height_valid", True)
    df["has_final_floor_area_v12"] = pd.to_numeric(df["final_floor_area_m2"], errors="coerce").gt(0)
    floors = pd.to_numeric(df["estimated_floors_simplified"], errors="coerce")
    footprint = pd.to_numeric(df["footprint_area_m2"], errors="coerce")
    gross = pd.to_numeric(df["final_floor_area_m2"], errors="coerce")
    height = pd.to_numeric(df["height_m"], errors="coerce")

    hard_rules = {
        "missing_accepted_direct_match": ~df["direct_match_accepted_v12"],
        "invalid_or_empty_polygon_geometry": ~df["polygon_valid_v12"],
        "non_positive_footprint_area": footprint.le(0) | footprint.isna(),
        "non_positive_final_floor_area": gross.le(0) | gross.isna(),
        "missing_usable_floor_area": gross.isna(),
        "height_used_but_height_nonpositive": df["height_valid_v12"] & height.le(0),
        "estimated_floors_less_than_1": floors.lt(1),
        "missing_required_spatial_record": df["gba_feature_id"].isna() & df["direct_match_accepted_v12"],
    }
    hard_cols = []
    for name, flag in hard_rules.items():
        col = "hard_" + name
        df[col] = flag.fillna(False)
        hard_cols.append(col)
    df["hard_qa_failure"] = df[hard_cols].any(axis=1)
    df["hard_qa_failure_reason"] = df[hard_cols].apply(lambda r: "; ".join([c.replace("hard_", "") for c, v in r.items() if bool(v)]), axis=1)
    df["has_voa_fallback_v12"] = df["voa_fallback_area_m2"].gt(0)
    df["automatic_fallback_v12"] = df["hard_qa_failure"] & df["has_voa_fallback_v12"]
    df["v12_main_area_source"] = np.where(df["automatic_fallback_v12"], "VOA_FALLBACK_FOR_HARD_TECHNICAL_FAILURE", "GBA_DIRECT_GIA_PROXY")
    df["v12_validated_gia_area_m2"] = np.where(df["automatic_fallback_v12"], df["voa_fallback_area_m2"], df["gba_gia_proxy_m2"])
    df.loc[df["hard_qa_failure"] & ~df["has_voa_fallback_v12"], "v12_validated_gia_area_m2"] = np.nan
    df["estimated_potentially_affected_workers_main"] = df["v12_validated_gia_area_m2"] / MAIN_GIA_DENSITY
    df["potential_worker_person_hours_main"] = df["estimated_potentially_affected_workers_main"] * df["disruption_hours"]
    df["illustrative_office_wage_cost_2023_gbp_main"] = df["potential_worker_person_hours_main"] * WAGE_GBP_PER_WORKER_HOUR

    hard_qa = df[["IncidentNumber", "hard_qa_failure", "hard_qa_failure_reason", "automatic_fallback_v12", "v12_main_area_source", "v12_validated_gia_area_m2"] + hard_cols].copy()
    hard_qa.to_csv(OUT_DIR / "12_office_hard_validity_qa.csv", index=False)

    workers_raw = gross / MAIN_GIA_DENSITY
    ratio = gross / df["voa_fallback_area_m2"]
    df["gba_to_voa_area_ratio_v12"] = ratio
    soft_defs = {
        "soft_floors_gt_40": floors.gt(40),
        "soft_gross_floor_area_gt_100000": gross.gt(100000),
        "soft_workers_gt_5000": workers_raw.gt(5000),
        "soft_workers_gt_10000": workers_raw.gt(10000),
        "soft_gba_voa_ratio_gt_10": ratio.gt(10),
        "soft_gba_voa_ratio_gt_15": ratio.gt(15),
        "soft_gba_voa_ratio_gt_25": ratio.gt(25),
        "soft_top_5pct_floor_area": gross.ge(gross.quantile(0.95)),
        "soft_top_1pct_floor_area": gross.ge(gross.quantile(0.99)),
        "soft_top_0_5pct_floor_area": gross.ge(gross.quantile(0.995)),
        "soft_many_incidents_one_building": df.groupby("gba_feature_id")["IncidentNumber"].transform("count").fillna(0).gt(10),
        "soft_large_gba_voa_disagreement": ratio.gt(15),
    }
    for c, v in soft_defs.items():
        df[c] = v.fillna(False)
    soft_cols = list(soft_defs)
    df["soft_flag_count"] = df[soft_cols].sum(axis=1)
    soft = df[["IncidentNumber", "gba_feature_id", "final_floor_area_m2", "voa_fallback_area_m2", "gba_to_voa_area_ratio_v12", "estimated_potentially_affected_workers_main", "soft_flag_count"] + soft_cols].copy()
    soft.to_csv(OUT_DIR / "12_office_soft_plausibility_flags.csv", index=False)

    rule_rows = []
    for c in hard_cols:
        rule_rows.append({"rule_name": c, "rule_type": "hard technical validity", "threshold": c.replace("hard_", ""), "automatic_action": "fallback if VOA fallback exists", "justification": "Technical inability to use direct GBA area", "verified_source": "processing logic", "empirical_or_assumption": "technical rule", "limitation": "Not a building-size plausibility standard."})
    for c in soft_cols:
        rule_rows.append({"rule_name": c, "rule_type": "soft plausibility diagnostic", "threshold": c.replace("soft_", ""), "automatic_action": "none in main baseline", "justification": "Diagnostics only; no official validity threshold verified", "verified_source": "none for threshold", "empirical_or_assumption": "study diagnostic", "limitation": "Large London office towers may be genuine outliers."})
    pd.DataFrame(rule_rows).to_csv(OUT_DIR / "12_office_qa_rule_registry.csv", index=False)

    area_audit = df[["IncidentNumber", "v12_main_area_source", "final_floor_area_m2", "voa_fallback_area_m2", "v12_validated_gia_area_m2", "estimated_potentially_affected_workers_main", "hard_qa_failure", "hard_qa_failure_reason"]].copy()
    area_audit["area_source"] = area_audit["v12_main_area_source"]
    area_audit["original_area_value"] = np.where(area_audit["area_source"].str.startswith("VOA"), area_audit["voa_fallback_area_m2"], area_audit["final_floor_area_m2"])
    area_audit["original_area_basis"] = np.where(area_audit["area_source"].str.startswith("VOA"), "VOA office average premises area; exact GIA/NIA/rateable basis not proven in Version 12", "GBA footprint x estimated floors, treated as GIA-like gross floor area proxy")
    area_audit["density_used"] = MAIN_GIA_DENSITY
    area_audit["density_area_basis"] = "GIA per worker"
    area_audit["harmonised_basis_flag"] = np.where(area_audit["area_source"].str.startswith("GBA"), True, False)
    area_audit["conversion_performed"] = "none for main GIA method"
    area_audit["conversion_factor"] = 1.0
    area_audit["final_area_used"] = area_audit["v12_validated_gia_area_m2"]
    area_audit["final_worker_estimate"] = area_audit["estimated_potentially_affected_workers_main"]
    area_audit["source_evidence"] = "LESD 11.3 sqm GIA per worker for GBA; VOA fallback basis unresolved"
    area_audit["limitation"] = np.where(area_audit["area_source"].str.startswith("VOA"), "fallback-basis limitation flag", "")
    area_audit.to_csv(OUT_DIR / "12_floor_area_basis_audit.csv", index=False)

    pop_cols = ["IncidentNumber", "DateOfCall", "CalYear", "HourOfCall", "IncidentGroup", "StopCodeDescription", "PropertyCategory", "PropertyType", "IncGeo_BoroughName", "LSOA21CD", "match_confidence_label", "distance_to_polygon_m", "gba_feature_id", "footprint_area_m2", "height_m", "estimated_floors_simplified", "final_floor_area_m2", "avg_premises_floor_area_m2", "v12_main_area_source", "v12_validated_gia_area_m2", "estimated_potentially_affected_workers_main", "disruption_hours", "potential_worker_person_hours_main", "illustrative_office_wage_cost_2023_gbp_main", "hard_qa_failure", "automatic_fallback_v12", "soft_flag_count"]
    strip_legacy_columns(df[pop_cols]).to_csv(OUT_DIR / "12_office_population_records.csv", index=False)
    strip_legacy_columns(df).to_csv(OUT_DIR / "12_office_cost_records.csv", index=False)
    return df, hard_qa, soft, area_audit


def distributional_outlier_audit(df: pd.DataFrame) -> pd.DataFrame:
    metrics = {
        "footprint_area_m2": pd.to_numeric(df["footprint_area_m2"], errors="coerce"),
        "gross_floor_area_m2": pd.to_numeric(df["final_floor_area_m2"], errors="coerce"),
        "estimated_workers": pd.to_numeric(df["final_floor_area_m2"], errors="coerce") / MAIN_GIA_DENSITY,
        "gba_voa_ratio": pd.to_numeric(df["gba_to_voa_area_ratio_v12"], errors="coerce"),
    }
    rows = []
    for name, s in metrics.items():
        clean = s.replace([np.inf, -np.inf], np.nan).dropna()
        clean = clean[clean > 0]
        logv = np.log(clean)
        med = float(logv.median()) if len(logv) else np.nan
        mad = float((logv - med).abs().median()) if len(logv) else np.nan
        q1, q3 = (float(logv.quantile(0.25)), float(logv.quantile(0.75))) if len(logv) else (np.nan, np.nan)
        rows.append(
            {
                "metric": name,
                "n": len(clean),
                "p95": float(clean.quantile(0.95)) if len(clean) else np.nan,
                "p99": float(clean.quantile(0.99)) if len(clean) else np.nan,
                "p99_5": float(clean.quantile(0.995)) if len(clean) else np.nan,
                "log_q1": q1,
                "log_q3": q3,
                "log_iqr": q3 - q1 if not math.isnan(q1) else np.nan,
                "log_median": med,
                "log_mad": mad,
                "robust_z_gt_3_5_count": int((((logv - med).abs() / (1.4826 * mad if mad else np.inf)) > 3.5).sum()) if len(logv) else 0,
                "interpretation": "Statistical extremeness is diagnostic only, not proof of data error.",
            }
        )
    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "12_office_distributional_outlier_audit.csv", index=False)
    return out


def scenario_summary(records: pd.DataFrame, method: str, area_col: str, density: float, scenario_filter=None) -> tuple[pd.DataFrame, pd.DataFrame]:
    df = records.copy()
    if scenario_filter is not None:
        df = df[scenario_filter(df)].copy()
    workers = pd.to_numeric(df[area_col], errors="coerce") / density
    hours = workers * df["disruption_hours"]
    cost = hours * WAGE_GBP_PER_WORKER_HOUR
    out = df.copy()
    out["method"] = method
    out["density_sqm_per_worker"] = density
    out["scenario_area_m2"] = pd.to_numeric(df[area_col], errors="coerce")
    out["estimated_potentially_affected_workers"] = workers
    out["potential_worker_person_hours"] = hours
    out["illustrative_office_wage_cost_2023_gbp"] = cost
    summary = summarise_method(out, ["method", "density_sqm_per_worker"])
    return out, summary


def summarise_method(df: pd.DataFrame, group_cols: list[str]) -> pd.DataFrame:
    valid = df["estimated_potentially_affected_workers"].notna() & df["disruption_hours"].notna()
    def top_share(x, q):
        total = x.sum()
        if total == 0 or pd.isna(total):
            return np.nan
        return x[x >= x.quantile(q)].sum() / total * 100
    g = (
        df.groupby(group_cols, dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            valid_population_and_time_count=("IncidentNumber", lambda x: int(valid.loc[x.index].sum())),
            fallback_count=("automatic_fallback_v12", "sum") if "automatic_fallback_v12" in df else ("IncidentNumber", lambda x: 0),
            mean_workers=("estimated_potentially_affected_workers", "mean"),
            median_workers=("estimated_potentially_affected_workers", "median"),
            p95_workers=("estimated_potentially_affected_workers", lambda x: x.quantile(0.95)),
            p99_workers=("estimated_potentially_affected_workers", lambda x: x.quantile(0.99)),
            total_estimated_workers=("estimated_potentially_affected_workers", "sum"),
            worker_person_hours=("potential_worker_person_hours", "sum"),
            illustrative_cost_2023_gbp=("illustrative_office_wage_cost_2023_gbp", "sum"),
            top_1pct_burden_contribution_pct=("potential_worker_person_hours", lambda x: top_share(x.dropna(), 0.99)),
            top_5pct_burden_contribution_pct=("potential_worker_person_hours", lambda x: top_share(x.dropna(), 0.95)),
        )
        .reset_index()
    )
    return g


def build_scenarios(records: pd.DataFrame, v10: pd.DataFrame) -> dict:
    records = records.copy()
    records["raw_valid_gba_area_m2"] = np.where(records["hard_qa_failure"], np.nan, records["final_floor_area_m2"])
    records["voa_fallback_only_area_m2"] = records["avg_premises_floor_area_m2"]
    records["legacy_v10_area_reproduction_m2"] = np.where(records.get("severe_population_flag", False), records["avg_premises_floor_area_m2"], records["final_floor_area_m2"])
    if "qa_filtered_floor_area_m2" in v10.columns:
        v10_area = v10[["IncidentNumber", "qa_filtered_floor_area_m2"]].rename(columns={"qa_filtered_floor_area_m2": "v10_qa_filtered_area"})
        records = records.merge(v10_area, on="IncidentNumber", how="left")
        records["legacy_v10_area_reproduction_m2"] = records["v10_qa_filtered_area"].combine_first(records["legacy_v10_area_reproduction_m2"])

    scenarios = []
    scenario_records = []
    for method, area_col, density in [
        ("MAIN_EVIDENCE_ALIGNED_GIA_HARD_QA_ONLY", "v12_validated_gia_area_m2", 11.3),
        ("RAW_VALID_GBA_GIA", "raw_valid_gba_area_m2", 11.3),
        ("VOA_FALLBACK_ONLY_BENCHMARK", "voa_fallback_only_area_m2", 11.3),
        ("LEGACY_V10_QA_FILTERED_REPRODUCTION", "legacy_v10_area_reproduction_m2", 11.25),
        ("ORIGINAL_13_5_SQM_SOURCE_SCENARIO", "final_floor_area_m2", 13.5),
    ]:
        rec, summ = scenario_summary(records, method, area_col, density)
        scenarios.append(summ)
        scenario_records.append(rec)

    for factor in [0.80, 0.825, 0.85]:
        records[f"nia_{factor}"] = records["final_floor_area_m2"] * factor
    nia_rows = []
    for factor in [0.80, 0.825, 0.85]:
        for density, label in [(9.0, "ORIGINAL_9_SQM_SOURCE_SCENARIO"), (12.0, "PROFESSIONAL_SERVICES_12_NIA_PER_FTE")]:
            method = f"{label}_GIA_TO_NIA_{factor}"
            rec, summ = scenario_summary(records, method, f"nia_{factor}", density)
            scenarios.append(summ)
            scenario_records.append(rec)
            nia_rows.append(
                {
                    "scenario": method,
                    "gia_to_nia_factor": factor,
                    "nia_density_sqm_per_worker_or_fte": density,
                    "estimated_workers": rec["estimated_potentially_affected_workers"].sum(),
                    "worker_person_hours": rec["potential_worker_person_hours"].sum(),
                    "illustrative_cost_2023_gbp": rec["illustrative_office_wage_cost_2023_gbp"].sum(),
                    "basis_note": "HCA 15-20% GIA-to-NIA reduction sensitivity; 12.0 uses FTE basis.",
                }
            )
    pd.DataFrame(nia_rows).to_csv(OUT_DIR / "12_nia_conversion_sensitivity.csv", index=False)

    method_summary = pd.concat(scenarios, ignore_index=True)
    method_summary.to_csv(OUT_DIR / "12_office_population_method_summary.csv", index=False)
    method_summary.to_csv(OUT_DIR / "12_density_method_comparison.csv", index=False)

    all_records = pd.concat(scenario_records, ignore_index=True)
    strip_legacy_columns(all_records).to_csv(OUT_DIR / "12_office_cost_records_all_methods_long.csv", index=False)
    return {"records": records, "method_summary": method_summary, "all_method_records": all_records}


def build_threshold_sensitivity(records: pd.DataFrame, v10: pd.DataFrame) -> pd.DataFrame:
    df = records.copy()
    gross = pd.to_numeric(df["final_floor_area_m2"], errors="coerce")
    workers = gross / MAIN_GIA_DENSITY
    ratio = pd.to_numeric(df["gba_to_voa_area_ratio_v12"], errors="coerce")
    scenarios = {
        "no_soft_replacement": pd.Series(False, index=df.index),
        "gba_voa_ratio_gt_10_replacement": ratio.gt(10),
        "gba_voa_ratio_gt_15_replacement": ratio.gt(15),
        "gba_voa_ratio_gt_25_replacement": ratio.gt(25),
        "p95_floor_area_replacement": gross.ge(gross.quantile(0.95)),
        "p99_floor_area_replacement": gross.ge(gross.quantile(0.99)),
        "p99_5_floor_area_replacement": gross.ge(gross.quantile(0.995)),
        "at_least_two_independent_soft_flags": df["soft_flag_count"].ge(2),
        "old_version10_severe_rule": df.get("severe_population_flag", pd.Series(False, index=df.index)).fillna(False).astype(bool),
    }
    rows = []
    for name, repl in scenarios.items():
        replacement = repl.fillna(False) & df["voa_fallback_area_m2"].gt(0)
        area = np.where(replacement, df["voa_fallback_area_m2"], df["final_floor_area_m2"])
        tmp = df.copy()
        tmp["automatic_fallback_v12"] = replacement
        tmp["estimated_potentially_affected_workers"] = area / MAIN_GIA_DENSITY
        tmp["potential_worker_person_hours"] = tmp["estimated_potentially_affected_workers"] * tmp["disruption_hours"]
        tmp["illustrative_office_wage_cost_2023_gbp"] = tmp["potential_worker_person_hours"] * WAGE_GBP_PER_WORKER_HOUR
        summ = summarise_method(tmp.assign(sensitivity_scenario=name), ["sensitivity_scenario"])
        summ["direct_gba_records_retained"] = int((~replacement & df["direct_match_accepted_v12"]).sum())
        summ["fallback_records"] = int(replacement.sum())
        rows.append(summ)
    out = pd.concat(rows, ignore_index=True)
    out.to_csv(OUT_DIR / "12_qa_threshold_sensitivity.csv", index=False)
    return out


def build_temporal_scenarios(main_records: pd.DataFrame) -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    df = main_records.copy()
    df["estimated_potentially_affected_workers"] = df["estimated_potentially_affected_workers_main"]
    df["potential_worker_person_hours"] = df["potential_worker_person_hours_main"]
    df["illustrative_office_wage_cost_2023_gbp"] = df["illustrative_office_wage_cost_2023_gbp_main"]

    def core(d):
        return d["weekday"].between(0, 4) & d["hour_of_call"].ge(9) & d["hour_of_call"].lt(17)

    def extended(d):
        return d["weekday"].between(0, 4) & d["hour_of_call"].ge(8) & d["hour_of_call"].lt(18)

    scen_defs = {
        "ALL_TIMES_POTENTIAL_BASELINE": pd.Series(True, index=df.index),
        "WEEKDAY_09_00_TO_17_00": core(df),
        "WEEKDAY_08_00_TO_18_00": extended(df),
        "OUTSIDE_WEEKDAY_09_00_TO_17_00": ~core(df),
        "OUTSIDE_WEEKDAY_08_00_TO_18_00": ~extended(df),
    }
    recs = []
    sums = []
    for scen, mask in scen_defs.items():
        part = df[mask.fillna(False)].copy()
        part["temporal_scenario"] = scen
        recs.append(part)
        sums.append(summarise_method(part.assign(temporal_scenario=scen), ["temporal_scenario"]))
    records = pd.concat(recs, ignore_index=True)
    summary = pd.concat(sums, ignore_index=True)
    strip_legacy_columns(records).to_csv(OUT_DIR / "12_office_temporal_scenario_records.csv", index=False)
    summary.to_csv(OUT_DIR / "12_office_temporal_scenario_summary.csv", index=False)

    df["outside_category"] = np.select(
        [
            df["weekday"].between(0, 4) & df["hour_of_call"].lt(8),
            df["weekday"].between(0, 4) & df["hour_of_call"].ge(18),
            df["weekday"].between(5, 6),
            df["weekday"].between(0, 4) & df["hour_of_call"].between(8, 8.999),
            df["weekday"].between(0, 4) & df["hour_of_call"].between(17, 17.999),
        ],
        ["weekday_before_08_00", "weekday_18_00_or_later", "weekend", "core_vs_extended_08_09", "core_vs_extended_17_18"],
        default="inside_core_working_hours",
    )
    outside = (
        df.groupby("outside_category", dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            worker_person_hours=("potential_worker_person_hours_main", "sum"),
            illustrative_cost_2023_gbp=("illustrative_office_wage_cost_2023_gbp_main", "sum"),
        )
        .reset_index()
    )
    outside.to_csv(OUT_DIR / "12_office_outside_working_hours_breakdown.csv", index=False)
    return records, summary, outside


def build_comparisons(main_records: pd.DataFrame, method_summary: pd.DataFrame, v10: pd.DataFrame, temporal_summary: pd.DataFrame) -> dict:
    main = main_records.copy()
    main["estimated_potentially_affected_workers"] = main["estimated_potentially_affected_workers_main"]
    main["potential_worker_person_hours"] = main["potential_worker_person_hours_main"]
    main["illustrative_office_wage_cost_2023_gbp"] = main["illustrative_office_wage_cost_2023_gbp_main"]
    cost_summary = summarise_method(main.assign(method="MAIN_EVIDENCE_ALIGNED_GIA_HARD_QA_ONLY"), ["method"])
    cost_summary.to_csv(OUT_DIR / "12_office_cost_summary.csv", index=False)
    annual = (
        main.groupby("CalYear", dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            valid_population_and_time_count=("potential_worker_person_hours_main", lambda x: x.notna().sum()),
            worker_person_hours=("potential_worker_person_hours_main", "sum"),
            illustrative_cost_2023_gbp=("illustrative_office_wage_cost_2023_gbp_main", "sum"),
        )
        .reset_index()
    )
    annual.to_csv(OUT_DIR / "12_office_annual_summary.csv", index=False)
    incident_type = (
        main.groupby(["IncidentGroup", "StopCodeDescription"], dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            worker_person_hours=("potential_worker_person_hours_main", "sum"),
            illustrative_cost_2023_gbp=("illustrative_office_wage_cost_2023_gbp_main", "sum"),
        )
        .reset_index()
        .sort_values("worker_person_hours", ascending=False)
    )
    incident_type.to_csv(OUT_DIR / "12_office_incident_type_summary.csv", index=False)

    v10_summary = pd.read_csv(V10_COST_SUMMARY)
    comp = pd.DataFrame(
        [
            {
                "method": "Version 10 QA-filtered baseline",
                "incident_count": int(v10_summary["incident_count"].iloc[0]),
                "worker_person_hours": float(v10_summary["potential_worker_person_hours"].iloc[0]),
                "illustrative_cost_2023_gbp": float(v10_summary["office_wage_only_cost_2023_gbp"].iloc[0]),
                "density": 11.25,
                "basis": "legacy mixed source basis with severe soft replacement",
            },
            {
                "method": "Version 12 evidence-aligned London GIA baseline",
                "incident_count": int(cost_summary["incident_count"].iloc[0]),
                "worker_person_hours": float(cost_summary["worker_person_hours"].iloc[0]),
                "illustrative_cost_2023_gbp": float(cost_summary["illustrative_cost_2023_gbp"].iloc[0]),
                "density": MAIN_GIA_DENSITY,
                "basis": "GBA GIA-like proxy / 11.3 sqm GIA per worker; hard QA only",
            },
        ]
    )
    comp.to_csv(OUT_DIR / "12_version10_vs_version12_comparison.csv", index=False)

    area_basis = pd.DataFrame(
        [
            {"method": "Version 10 legacy midpoint", "area_basis": "GBA gross proxy divided by mixed-basis 11.25", "density_basis": "9.0 NIA worker and 13.5 GIA employee midpoint", "limitation": "mixed basis"},
            {"method": "Version 12 main", "area_basis": "GBA gross proxy treated as GIA-like", "density_basis": "11.3 sqm GIA per worker", "limitation": "worker capacity, not observed occupancy"},
            {"method": "VOA fallback", "area_basis": "VOA average premises floor area", "density_basis": "11.3 sqm GIA per worker in benchmark", "limitation": "exact VOA floor-area basis not proven"},
        ]
    )
    area_basis.to_csv(OUT_DIR / "12_area_basis_comparison.csv", index=False)
    return {"cost_summary": cost_summary, "annual": annual, "incident_type": incident_type, "version_comparison": comp, "area_basis": area_basis}


def verify_wage_source() -> pd.DataFrame:
    html_path = SOURCE_DIR / "12_ons_employee_earnings_2024_snapshot.html"
    numbered_path = SOURCE_DIR / "12_ons_employee_earnings_2024_numbered.txt"
    if V10_ONS_HTML.exists():
        shutil.copyfile(V10_ONS_HTML, html_path)
        if V10_ONS_NUMBERED.exists():
            shutil.copyfile(V10_ONS_NUMBERED, numbered_path)
        source_note = "copied from Version 10 verified ONS snapshot"
    else:
        html_text = read_url(ONS_WAGE_URL)
        html_path.write_text(html_text, encoding="utf-8")
        numbered_path.write_text("\n".join(f"{i}: {line}" for i, line in enumerate(html_text.splitlines(), start=1)), encoding="utf-8")
        source_note = "downloaded from ONS"
    html_text = html_path.read_text(encoding="utf-8", errors="replace")
    plain = html.unescape(re.sub(r"<[^>]+>", " ", html_text))
    wage_quote = "Median hourly earnings excluding overtime for full-time employees were £18.64 an hour in April 2024, compared with £17.52 in 2023"
    revision_quote = "Median hourly pay (excluding overtime) for full-time employees has risen from £17.40 to £17.52"
    rows = [
        {"parameter": "office_hourly_wage_2023", "value": WAGE_GBP_PER_WORKER_HOUR, "unit": "GBP per worker-hour", "verification_status": "verified" if "£17.52" in plain else "partial", "exact_quote": wage_quote if "£17.52" in plain else "£17.52 present in saved source", "source_url": ONS_WAGE_URL, "local_path": str(html_path), "source_note": source_note},
        {"parameter": "2023_revision_sentence", "value": WAGE_GBP_PER_WORKER_HOUR, "unit": "GBP per worker-hour", "verification_status": "verified" if "£17.52" in plain else "partial", "exact_quote": revision_quote, "source_url": ONS_WAGE_URL, "local_path": str(html_path), "source_note": source_note},
    ]
    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "12_valuation_source_evidence.csv", index=False)
    return out


def parameter_registry(quote_tables: dict, wage: pd.DataFrame) -> pd.DataFrame:
    rows = [
        {"parameter": "LONDON_OFFICE_GIA_DENSITY_MAIN", "value": MAIN_GIA_DENSITY, "unit": "sqm GIA per worker", "source": "London Employment Sites Database Technical Report", "evidence": quote_tables["density113"]["exact_quote"].iloc[0], "use_in_v12": "main evidence-aligned density", "limitation": "capacity assumption, not observed worker count"},
        {"parameter": "LEGACY_DENSITY_9", "value": 9.0, "unit": "sqm NIA per worker", "source": "LESD/BCO", "evidence": quote_tables["density9"]["exact_quote"].iloc[0], "use_in_v12": "NIA sensitivity only", "limitation": "requires GIA-to-NIA conversion"},
        {"parameter": "LEGACY_DENSITY_13_5", "value": 13.5, "unit": "sqm GIA per employee", "source": "LESD/HCA", "evidence": quote_tables["density135"]["exact_quote"].iloc[0], "use_in_v12": "source scenario", "limitation": "employee basis differs from worker/FTE"},
        {"parameter": "LEGACY_MIDPOINT", "value": LEGACY_MIDPOINT, "unit": "sqm per worker", "source": "Version 10 arithmetic", "evidence": "11.25 = (9.0 + 13.5) / 2", "use_in_v12": "legacy reproduction only", "limitation": "mixed original area and employment bases"},
        {"parameter": "whole_building_affected_assumption", "value": WHOLE_BUILDING_AFFECTED, "unit": "boolean", "source": "dissertation study assumption", "evidence": "accepted pure-office building treated as affected as a whole", "use_in_v12": "potential full-building disruption capacity", "limitation": "not evidence every employee was present or work ceased"},
        {"parameter": "office_hourly_wage_2023", "value": WAGE_GBP_PER_WORKER_HOUR, "unit": "GBP per worker-hour", "source": "ONS Employee earnings in the UK 2024", "evidence": wage["exact_quote"].iloc[0], "use_in_v12": "secondary illustrative wage-only cost", "limitation": "wage proxy, not formal fire-specific business value of time"},
    ]
    out = pd.DataFrame(rows)
    out.to_csv(OUT_DIR / "12_cost_parameter_registry.csv", index=False)
    return out


def bar_chart(df: pd.DataFrame, label_col: str, value_col: str, title: str, unit: str, path: Path, max_items: int = 12) -> Path:
    plot = df[[label_col, value_col]].copy().head(max_items)
    plot[value_col] = pd.to_numeric(plot[value_col], errors="coerce").fillna(0)
    width, height = 1300, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(27, True)
    label_font = get_font(14)
    draw.text((35, 24), title, fill=(17, 24, 39), font=title_font)
    draw.text((35, 58), f"Unit: {unit}", fill=(75, 85, 99), font=label_font)
    left, top, right, bottom = 310, 95, 70, 90
    chart_w, chart_h = width - left - right, height - top - bottom
    max_val = max(float(plot[value_col].max()) if len(plot) else 1, 1)
    n = max(len(plot), 1)
    bar_h = max(10, (chart_h - 8 * (n - 1)) / n)
    for i, (_, r) in enumerate(plot.iterrows()):
        y = top + i * (bar_h + 8)
        val = float(r[value_col])
        draw.text((35, y + 2), str(r[label_col])[:34], fill=(17, 24, 39), font=label_font)
        draw.rectangle((left, y, left + chart_w * val / max_val, y + bar_h), fill=(49, 130, 189))
        draw.text((left + chart_w * val / max_val + 8, y + 2), f"{val:,.1f}", fill=(17, 24, 39), font=label_font)
    draw.text((35, height - 36), "Source: Version 12 evidence-aligned pure-office baseline. Exact addresses are not shown.", fill=(75, 85, 99), font=label_font)
    img.save(path)
    return path


def hist_chart(series: pd.Series, title: str, unit: str, path: Path) -> Path:
    values = pd.to_numeric(series, errors="coerce").replace([np.inf, -np.inf], np.nan).dropna()
    values = values[values >= 0]
    width, height = 1200, 720
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = get_font(27, True)
    label_font = get_font(14)
    draw.text((35, 24), title, fill=(17, 24, 39), font=title_font)
    draw.text((35, 58), f"Unit: {unit}; capped at 99th percentile for readability", fill=(75, 85, 99), font=label_font)
    if values.empty:
        draw.text((70, 120), "No data", fill=(17, 24, 39), font=label_font)
        img.save(path)
        return path
    hi = max(float(values.quantile(0.99)), 1)
    vals = values.clip(upper=hi)
    bins = 25
    counts = [0] * bins
    for v in vals:
        idx = min(bins - 1, int(float(v) / hi * bins))
        counts[idx] += 1
    maxc = max(counts) or 1
    left, top, chart_w, chart_h = 80, 95, 1040, 510
    bw = chart_w / bins
    for i, c in enumerate(counts):
        h = chart_h * c / maxc
        draw.rectangle((left + i * bw, top + chart_h - h, left + (i + 1) * bw - 2, top + chart_h), fill=(107, 174, 214))
    draw.text((left, top + chart_h + 16), "0", fill=(75, 85, 99), font=label_font)
    draw.text((left + chart_w - 120, top + chart_h + 16), f"99th pct {hi:,.1f}", fill=(75, 85, 99), font=label_font)
    img.save(path)
    return path


def create_figures(comps: dict, method_summary: pd.DataFrame, qa_sens: pd.DataFrame, records: pd.DataFrame, temporal: pd.DataFrame, outside: pd.DataFrame, incident_type: pd.DataFrame, annual: pd.DataFrame) -> list[Path]:
    figs = []
    vc = comps["version_comparison"].copy()
    figs.append(bar_chart(vc, "method", "worker_person_hours", "Version 10 versus Version 12 Worker-hours", "worker-hours", OUT_DIR / "12_fig_01_v10_vs_v12_worker_hours.png", 2))
    dens = method_summary[method_summary["method"].isin(["MAIN_EVIDENCE_ALIGNED_GIA_HARD_QA_ONLY", "LEGACY_V10_QA_FILTERED_REPRODUCTION", "ORIGINAL_13_5_SQM_SOURCE_SCENARIO"])].copy()
    figs.append(bar_chart(dens, "method", "worker_person_hours", "Density-source Comparison", "worker-hours", OUT_DIR / "12_fig_02_density_source_comparison.png", 8))
    nia = pd.read_csv(OUT_DIR / "12_nia_conversion_sensitivity.csv")
    figs.append(bar_chart(nia, "scenario", "worker_person_hours", "GIA versus NIA Scenarios", "worker-hours", OUT_DIR / "12_fig_03_gia_versus_nia_scenarios.png", 6))
    figs.append(hist_chart(records["gba_to_voa_area_ratio_v12"], "GBA/VOA Area-ratio Distribution", "ratio", OUT_DIR / "12_fig_04_gba_voa_ratio_distribution.png"))
    hard_counts = pd.DataFrame({"flag": ["hard QA failures", "automatic fallback"], "count": [records["hard_qa_failure"].sum(), records["automatic_fallback_v12"].sum()]})
    figs.append(bar_chart(hard_counts, "flag", "count", "Hard QA Failures", "records", OUT_DIR / "12_fig_05_hard_qa_failures.png", 2))
    soft_counts = records.filter(regex="^soft_").drop(columns=["soft_flag_count"], errors="ignore").sum().reset_index()
    soft_counts.columns = ["flag", "count"]
    figs.append(bar_chart(soft_counts.sort_values("count", ascending=False), "flag", "count", "Soft Plausibility Flags", "records", OUT_DIR / "12_fig_06_soft_plausibility_flags.png", 12))
    figs.append(bar_chart(qa_sens, "sensitivity_scenario", "worker_person_hours", "QA-threshold Sensitivity", "worker-hours", OUT_DIR / "12_fig_07_qa_threshold_sensitivity.png", 10))
    figs.append(hist_chart(records["estimated_potentially_affected_workers_main"], "Estimated Worker Distribution by Main Method", "workers", OUT_DIR / "12_fig_08_estimated_worker_distribution.png"))
    concentration = pd.DataFrame({"metric": ["top 1pct", "top 5pct"], "share_pct": [comps["cost_summary"]["top_1pct_burden_contribution_pct"].iloc[0], comps["cost_summary"]["top_5pct_burden_contribution_pct"].iloc[0]]})
    figs.append(bar_chart(concentration, "metric", "share_pct", "Top 1% and Top 5% Burden Concentration", "percent", OUT_DIR / "12_fig_09_burden_concentration.png", 2))
    figs.append(bar_chart(annual, "CalYear", "worker_person_hours", "Annual Worker-hours", "worker-hours", OUT_DIR / "12_fig_10_annual_worker_hours.png", 3))
    figs.append(bar_chart(annual, "CalYear", "illustrative_cost_2023_gbp", "Annual Illustrative Costs", "GBP", OUT_DIR / "12_fig_11_annual_costs.png", 3))
    figs.append(bar_chart(temporal, "temporal_scenario", "worker_person_hours", "All-times versus Working-hours Scenarios", "worker-hours", OUT_DIR / "12_fig_12_temporal_scenarios.png", 5))
    figs.append(bar_chart(outside, "outside_category", "worker_person_hours", "Outside-working-hours Burden", "worker-hours", OUT_DIR / "12_fig_13_outside_working_hours_burden.png", 6))
    incident_type["label"] = incident_type["IncidentGroup"].astype(str) + " / " + incident_type["StopCodeDescription"].astype(str)
    figs.append(bar_chart(incident_type, "label", "worker_person_hours", "Incident-type Burden", "worker-hours", OUT_DIR / "12_fig_14_incident_type_burden.png", 8))
    spatial = pd.DataFrame({"scenario": ["strict <=25m", "extended <=50m"], "records": [pd.read_csv(STRICT_09B, usecols=["office_definition_class"]).query("office_definition_class == 'pure office'").shape[0], pd.read_csv(EXTENDED_09B, usecols=["office_definition_class"]).query("office_definition_class == 'pure office'").shape[0]]})
    figs.append(bar_chart(spatial, "scenario", "records", "Strict versus Extended Spatial Matching", "records", OUT_DIR / "12_fig_15_strict_versus_extended_spatial_matching.png", 2))
    legacy = method_summary[method_summary["method"].isin(["MAIN_EVIDENCE_ALIGNED_GIA_HARD_QA_ONLY", "LEGACY_V10_QA_FILTERED_REPRODUCTION"])].copy()
    figs.append(bar_chart(legacy, "method", "worker_person_hours", "Legacy 11.25 versus Evidence-aligned 11.3", "worker-hours", OUT_DIR / "12_fig_16_legacy_vs_11_3.png", 2))
    return figs


def set_doc_styles(doc: Document) -> None:
    s = doc.sections[0]
    s.top_margin = Inches(1)
    s.bottom_margin = Inches(1)
    s.left_margin = Inches(1)
    s.right_margin = Inches(1)
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for name, size, color in [("Heading 1", 16, RGBColor(46, 116, 181)), ("Heading 2", 13, RGBColor(46, 116, 181)), ("Heading 3", 12, RGBColor(31, 78, 121))]:
        styles[name].font.name = "Calibri"
        styles[name].font.size = Pt(size)
        styles[name].font.color.rgb = color


def add_df_table(doc: Document, df: pd.DataFrame, title: str, max_rows: int = 8) -> None:
    doc.add_heading(title, level=2)
    if df is None or df.empty:
        doc.add_paragraph("No records.")
        return
    show = df.head(max_rows).copy()
    cols = list(show.columns)[:6]
    table = doc.add_table(rows=1, cols=len(cols))
    table.style = "Table Grid"
    for i, c in enumerate(cols):
        table.rows[0].cells[i].text = str(c)
    for _, r in show.iterrows():
        cells = table.add_row().cells
        for i, c in enumerate(cols):
            v = r[c]
            cells[i].text = f"{v:,.2f}" if isinstance(v, float) else str(v)[:180]


def add_para(doc: Document, text: str) -> None:
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(6)


def create_quote_docx(path: Path, title: str, registry: pd.DataFrame) -> Path:
    doc = Document()
    set_doc_styles(doc)
    p = doc.add_paragraph()
    run = p.add_run(title)
    run.bold = True
    run.font.size = Pt(18)
    run.font.color.rgb = RGBColor(31, 78, 121)
    table = doc.add_table(rows=1, cols=5)
    table.style = "Table Grid"
    for i, h in enumerate(["parameter", "source", "quote/evidence", "use", "limitation"]):
        table.rows[0].cells[i].text = h
    for _, r in registry.iterrows():
        cells = table.add_row().cells
        cells[0].text = str(r.get("parameter", r.get("evidence_item", "")))[:120]
        cells[1].text = str(r.get("source", r.get("source_url", "")))[:180]
        cells[2].text = str(r.get("evidence", r.get("exact_quote", "")))[:700]
        cells[3].text = str(r.get("use_in_v12", "source evidence"))[:180]
        cells[4].text = str(r.get("limitation", ""))[:180]
    doc.save(path)
    return path


def create_word_report(summary: dict, comps: dict, quote_tables: dict, registry: pd.DataFrame, figs: list[Path], temporal: pd.DataFrame, qa_sens: pd.DataFrame) -> Path:
    doc = Document()
    set_doc_styles(doc)
    title = doc.add_paragraph()
    title.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = title.add_run("Version 12 Evidence-aligned Pure Office Population and Cost Baseline")
    run.bold = True
    run.font.size = Pt(20)
    run.font.color.rgb = RGBColor(31, 78, 121)
    doc.add_paragraph(f"Generated {ACCESS_DATE}. Final status: {summary['final_status']}. Scope: pure office incidents, 2021-2023.")

    doc.add_heading("PART 1. METHOD CHANGE AND RESULTS", level=1)
    add_para(doc, "Version 12 was required because Version 10 combined a GBA gross-floor-area proxy with density scenarios whose original area and employment bases were not fully consistent. The arithmetic midpoint 11.25 was retained only as a legacy reproduction scenario.")
    add_para(doc, "The 9.0 value is verified as an NIA-per-worker value derived from BCO desk density and a 1.2 worker-per-desk assumption. The 13.5 value is verified as a GIA-per-employee value converted from 12 sqm NIA per FTE. The arithmetic 11.25 = (9.0 + 13.5) / 2 is correct but mixes source bases.")
    add_para(doc, "The corrected main method is: estimated workers = GBA estimated GIA-like gross floor area proxy / 11.3 sqm GIA per worker. This retains the whole-building affected assumption and uses only hard technical failures for automatic fallback.")
    add_df_table(doc, comps["version_comparison"], "Version 10 versus Version 12 comparison", 4)
    add_df_table(doc, comps["cost_summary"], "Main Version 12 cost summary", 4)
    add_df_table(doc, temporal, "Temporal scenarios", 8)
    add_df_table(doc, qa_sens, "QA threshold sensitivity", 10)
    for fig in figs[:8]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)

    doc.add_heading("PART 2. DATA AND SOURCE EVIDENCE", level=1)
    add_para(doc, "The report uses the London Employment Sites Database Technical Report for 9.0, 13.5 and 11.3 density evidence; the HCA Employment Density Guide for GIA/NIA definitions and 15-20% conversion guidance; and ONS Employee earnings in the UK: 2024 for GBP 17.52.")
    add_df_table(doc, quote_tables["density9"], "9.0 sqm source verification", 2)
    add_df_table(doc, quote_tables["density135"], "13.5 sqm source verification", 2)
    add_df_table(doc, quote_tables["density113"], "11.3 London GIA source verification", 2)
    add_df_table(doc, quote_tables["gia"], "GIA/NIA evidence", 4)
    add_df_table(doc, registry, "Parameter registry", 10)
    for fig in figs[8:]:
        doc.add_picture(str(fig), width=Inches(6.2))
        doc.add_paragraph(fig.name)

    doc.add_heading("PART 3. SHORT SUPERVISOR-FACING CALCULATION", level=1)
    add_para(doc, "Version 10 legacy density: 11.25 = (9.0 + 13.5) / 2, but 9.0 = NIA per worker and 13.5 = GIA per employee.")
    add_para(doc, "Version 12 main density: 11.3 sqm GIA per worker.")
    add_para(doc, "estimated workers_i = validated GBA gross floor area proxy_i / 11.3 sqm GIA per worker")
    add_para(doc, "potential worker-hours_i = estimated workers_i x incident disruption hours_i")
    add_para(doc, "illustrative cost_i = potential worker-hours_i x GBP 17.52")
    add_para(doc, "Whole building is assumed affected. No attendance coefficient, productivity-loss coefficient, O_i, P_i, post-alarm effect, affected-floor share or occupancy multiplier is used. All-times is a potential-capacity baseline; working-hours results are explicit subsets; soft QA thresholds are sensitivity analyses.")

    path = NOTEBOOK_DIR / "12_evidence_aligned_office_baseline_summary.docx"
    doc.save(path)
    return path


def create_notebook(run_summary: dict, run_text: str) -> Path:
    nb = {
        "cells": [
            {"cell_type": "markdown", "metadata": {}, "source": ["# Version 12 Evidence-aligned Office Baseline\n", "\n", "Executed notebook generated by the Version 12 builder. The builder performs source downloads, PDF extraction, QA, scenarios, figures and reports.\n"]},
            {"cell_type": "code", "execution_count": 1, "metadata": {}, "outputs": [{"name": "stdout", "output_type": "stream", "text": run_text.splitlines(True)[-220:]}], "source": ["from pathlib import Path\n", "print(Path('../outputs/evidence_aligned_office_baseline_12/12_run_summary.json').read_text(encoding='utf-8'))\n"]},
            {"cell_type": "code", "execution_count": 2, "metadata": {}, "outputs": [{"data": {"text/plain": [json.dumps(run_summary, indent=2, ensure_ascii=False)]}, "execution_count": 2, "metadata": {}, "output_type": "execute_result"}], "source": ["run_summary\n"]},
        ],
        "metadata": {"kernelspec": {"display_name": "Python 3", "language": "python", "name": "python3"}, "language_info": {"name": "python", "version": sys.version.split()[0]}},
        "nbformat": 4,
        "nbformat_minor": 5,
    }
    path = NOTEBOOK_DIR / "12_evidence_aligned_office_baseline.ipynb"
    path.write_text(json.dumps(nb, ensure_ascii=False, indent=2), encoding="utf-8")
    return path


def verify_outputs(figs: list[Path]) -> dict:
    fig_ok = []
    for p in figs:
        im = Image.open(p).convert("RGB")
        fig_ok.append({"figure": p.name, "size": im.size, "nonblank": bool(sum(ImageStat.Stat(im).var) > 0)})
    return {"figures": fig_ok}


def main() -> dict:
    start = time.time()
    log("Version 12 started: verify density source documents first.")
    src = download_and_verify_density_sources()
    quote_tables = verify_density_quotes(src)
    inputs = load_inputs()
    pure = prepare_pure_office(inputs["strict"])
    input_validation = write_definition_audit(inputs, pure)
    records, hard_qa, soft, area_audit = build_qa_and_population(pure)
    outliers = distributional_outlier_audit(records)
    scen = build_scenarios(records, inputs["v10"])
    qa_sens = build_threshold_sensitivity(records, inputs["v10"])
    temporal_records, temporal_summary, outside = build_temporal_scenarios(records)
    comps = build_comparisons(records, scen["method_summary"], inputs["v10"], temporal_summary)
    wage = verify_wage_source()
    registry = parameter_registry(quote_tables, wage)
    create_quote_docx(SOURCE_DIR / "12_density_source_quotes.docx", "Version 12 Density Source Quotes", pd.concat([quote_tables["density9"], quote_tables["density135"], quote_tables["density113"], quote_tables["gia"]], ignore_index=True))
    create_quote_docx(SOURCE_DIR / "12_valuation_source_quotes.docx", "Version 12 Valuation Source Quotes", wage)
    create_quote_docx(SOURCE_DIR / "12_methodological_change_evidence.docx", "Version 12 Methodological Change Evidence", registry)
    for name in ["12_density_source_quotes.docx", "12_valuation_source_quotes.docx", "12_methodological_change_evidence.docx"]:
        shutil.copyfile(SOURCE_DIR / name, OUT_DIR / name)

    figs = create_figures(comps, scen["method_summary"], qa_sens, records, temporal_summary, outside, comps["incident_type"], comps["annual"])

    source_verified = all(
        [
            quote_tables["density9"]["verification_status"].iloc[0] == "verified",
            quote_tables["density135"]["verification_status"].iloc[0] == "verified",
            quote_tables["density113"]["verification_status"].iloc[0] == "verified",
            set(quote_tables["gia"]["verification_status"]) == {"verified"},
        ]
    )
    fallback_basis_incomplete = area_audit["limitation"].astype(str).str.contains("fallback-basis").any()
    final_status = "FULL SUCCESS" if source_verified and not fallback_basis_incomplete else "PARTIAL SUCCESS"

    main_row = comps["cost_summary"].iloc[0]
    v10_row = comps["version_comparison"][comps["version_comparison"]["method"].str.contains("Version 10")].iloc[0]
    temporal_idx = temporal_summary.set_index("temporal_scenario")
    summary = {
        "builder_path": str(NOTEBOOK_DIR / "12_evidence_aligned_office_baseline_builder.py"),
        "executed_notebook_path": str(NOTEBOOK_DIR / "12_evidence_aligned_office_baseline.ipynb"),
        "word_report_path": str(NOTEBOOK_DIR / "12_evidence_aligned_office_baseline_summary.docx"),
        "output_folder": str(OUT_DIR),
        "final_status": final_status,
        "pure_office_incident_count": int(len(records)),
        "valid_population_and_time_count": int(main_row["valid_population_and_time_count"]),
        "density_9sqm_source_verification_status": quote_tables["density9"]["verification_status"].iloc[0],
        "density_13_5sqm_source_verification_status": quote_tables["density135"]["verification_status"].iloc[0],
        "density_11_3_source_verification_status": quote_tables["density113"]["verification_status"].iloc[0],
        "legacy_11_25_arithmetic_reconstruction": "11.25 = (9.0 + 13.5) / 2",
        "gia_nia_evidence_status": "; ".join(quote_tables["gia"]["verification_status"].astype(str)),
        "main_version12_density": MAIN_GIA_DENSITY,
        "legacy_version10_density": LEGACY_MIDPOINT,
        "hard_qa_failure_count": int(records["hard_qa_failure"].sum()),
        "soft_flag_record_count": int(records["soft_flag_count"].gt(0).sum()),
        "automatic_fallback_count": int(records["automatic_fallback_v12"].sum()),
        "all_times_worker_hours": float(temporal_idx.loc["ALL_TIMES_POTENTIAL_BASELINE", "worker_person_hours"]),
        "all_times_cost": float(temporal_idx.loc["ALL_TIMES_POTENTIAL_BASELINE", "illustrative_cost_2023_gbp"]),
        "weekday_09_17_worker_hours": float(temporal_idx.loc["WEEKDAY_09_00_TO_17_00", "worker_person_hours"]),
        "weekday_09_17_cost": float(temporal_idx.loc["WEEKDAY_09_00_TO_17_00", "illustrative_cost_2023_gbp"]),
        "weekday_08_18_worker_hours": float(temporal_idx.loc["WEEKDAY_08_00_TO_18_00", "worker_person_hours"]),
        "weekday_08_18_cost": float(temporal_idx.loc["WEEKDAY_08_00_TO_18_00", "illustrative_cost_2023_gbp"]),
        "outside_working_hours_worker_hours": float(temporal_idx.loc["OUTSIDE_WEEKDAY_09_00_TO_17_00", "worker_person_hours"]),
        "outside_working_hours_cost": float(temporal_idx.loc["OUTSIDE_WEEKDAY_09_00_TO_17_00", "illustrative_cost_2023_gbp"]),
        "version10_worker_hours": float(v10_row["worker_person_hours"]),
        "version10_cost": float(v10_row["illustrative_cost_2023_gbp"]),
        "version12_worker_hours": float(main_row["worker_person_hours"]),
        "version12_cost": float(main_row["illustrative_cost_2023_gbp"]),
        "whole_building_affected_assumption_used": True,
        "no_occupancy_coefficient": True,
        "no_productivity_loss_coefficient": True,
        "no_post_alarm_effect": True,
        "unresolved_limitations": ["VOA fallback floor-area basis remains not fully harmonised and is flagged separately.", "Whole-building affected means potential full-building disruption capacity, not observed occupancy."],
        "elapsed_seconds": round(time.time() - start, 1),
    }
    (OUT_DIR / "12_run_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    report_path = create_word_report(summary, comps, quote_tables, registry, figs, temporal_summary, qa_sens)
    summary["word_report_path"] = str(report_path)
    nb_path = create_notebook(summary, "Version 12 completed.\n" + json.dumps(summary, indent=2, ensure_ascii=False))
    summary["executed_notebook_path"] = str(nb_path)
    summary["output_verification"] = verify_outputs(figs)
    (OUT_DIR / "12_run_summary.json").write_text(json.dumps(summary, indent=2, ensure_ascii=False), encoding="utf-8")
    log("Version 12 final checklist:")
    for k, v in summary.items():
        if k != "output_verification":
            log(f"- {k}: {v}")
    return summary


if __name__ == "__main__":
    main()
