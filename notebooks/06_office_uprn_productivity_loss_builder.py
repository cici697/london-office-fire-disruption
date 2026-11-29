from __future__ import annotations

import json
import math
import textwrap
from pathlib import Path
from zipfile import ZipFile

import numpy as np
import pandas as pd
from PIL import Image, ImageDraw, ImageFont
from docx import Document
from docx.shared import Inches, Pt


PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "06_office_uprn_productivity_loss.ipynb"
DOCX_PATH = PROJECT_DIR / "notebooks" / "06_office_uprn_productivity_loss_summary.docx"
OUTPUT_DIR = PROJECT_DIR / "outputs" / "office_productivity_loss"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"
VOA_FLOORSPACE_ZIP = PROJECT_DIR / "data_raw" / "VOA" / "NDR_Business_Floorspace_Tables_MSOA_LSOA_2023.zip"
VOA_STOCK_ZIP = PROJECT_DIR / "data_raw" / "VOA" / "NDR_Stock_of_Properties_Tables_MSOA_LSOA_2023.zip"

ASHE_HOURLY_VALUE_GBP = 19.67
ASHE_SOURCE = (
    "ONS Annual Survey of Hours and Earnings 2025: median hourly earnings "
    "excluding overtime for full-time employees were GBP 19.67 in April 2025."
)
ASHE_URL = (
    "https://www.ons.gov.uk/employmentandlabourmarket/peopleinwork/"
    "earningsandworkinghours/bulletins/annualsurveyofhoursandearnings/2025"
)


def safe_str(value: object) -> str:
    if pd.isna(value):
        return ""
    return str(value)


def valid_uprn(series: pd.Series) -> pd.Series:
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])


def has_coordinates(df: pd.DataFrame) -> pd.Series:
    return (
        df[["Easting_m", "Northing_m"]].notna().all(axis=1)
        | df[["Latitude", "Longitude"]].notna().all(axis=1)
        | df[["Easting_rounded", "Northing_rounded"]].notna().all(axis=1)
    )


def build_voa_lookup_from_zips() -> pd.DataFrame:
    def read_voa_table(zip_path: Path, filename: str, code_col: str, name_col: str) -> pd.DataFrame:
        with ZipFile(zip_path) as zf:
            with zf.open(filename) as handle:
                df = pd.read_csv(handle, dtype=str)
        geo_col = "geography" if "geography" in df.columns else "geographical_level_presented"
        out = df[[code_col, name_col, geo_col, "2023"]].copy()
        out.columns = ["LSOA21CD", "LSOA21NM", "geography", "value_2023"]
        out["value_2023"] = pd.to_numeric(
            out["value_2023"].astype(str).str.replace(",", "", regex=False),
            errors="coerce",
        )
        return out[out["LSOA21CD"].astype(str).str.startswith("E01")].copy()

    fs = read_voa_table(VOA_FLOORSPACE_ZIP, "table_FS_OA3_1.csv", "ons_code", "ons_name")
    stock = read_voa_table(VOA_STOCK_ZIP, "table_SOP_OA3_1.csv", "ons_area_codes", "ons_names")
    merged = fs.merge(stock, on=["LSOA21CD", "LSOA21NM"], suffixes=("_floorspace", "_count"))
    merged["building_group_final"] = "office"
    merged["voa_sector_for_lfb_group"] = "VOA office sector"
    merged["voa_floorspace_m2_2023"] = merged["value_2023_floorspace"] * 1000
    merged["voa_property_count_2023"] = merged["value_2023_count"]
    merged["avg_premises_floor_area_m2"] = (
        merged["voa_floorspace_m2_2023"] / merged["voa_property_count_2023"]
    )
    merged.loc[
        (merged["voa_floorspace_m2_2023"] <= 0)
        | (merged["voa_property_count_2023"] <= 0)
        | (merged["avg_premises_floor_area_m2"] <= 0),
        "avg_premises_floor_area_m2",
    ] = np.nan
    return merged[
        [
            "LSOA21CD",
            "LSOA21NM",
            "building_group_final",
            "voa_sector_for_lfb_group",
            "voa_floorspace_m2_2023",
            "voa_property_count_2023",
            "avg_premises_floor_area_m2",
        ]
    ].copy()


def load_office_data() -> tuple[pd.DataFrame, pd.DataFrame, pd.DataFrame]:
    needed_cols = [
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
    nonres = pd.read_csv(NON_DWELLING, usecols=lambda c: c in needed_cols, dtype={"IncidentNumber": str})
    nonres["PropertyType_clean"] = nonres["PropertyType"].astype(str).str.strip().str.lower()
    office_mask = (
        nonres["building_group"].astype(str).str.lower().eq("office")
        | nonres["PropertyType_clean"].str.contains("office|bank/building society|call centre", na=False)
    )
    office = nonres[office_mask & nonres["CalYear"].isin([2021, 2022, 2023])].copy()
    office["valid_uprn"] = valid_uprn(office["UPRN"])
    office["has_coordinates"] = has_coordinates(office)

    time = pd.read_csv(
        TIME_PROXY,
        usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"],
        dtype={"IncidentNumber": str},
    )
    office = office.merge(time, on="IncidentNumber", how="left")
    office["has_valid_time_proxy"] = office["incident_baseline_disruption_time_sec"].notna()
    office["disruption_hours"] = office["incident_baseline_disruption_time_sec"] / 3600

    lsoa = pd.read_csv(
        GROUPB_LSOA,
        usecols=["IncidentNumber", "LSOA21CD", "LSOA21NM"],
        dtype={"IncidentNumber": str, "LSOA21CD": str, "LSOA21NM": str},
    ).drop_duplicates("IncidentNumber")
    office = office.merge(lsoa, on="IncidentNumber", how="left")
    office["has_lsoa_link"] = office["LSOA21CD"].notna()

    final = pd.read_csv(
        FINAL_VALID,
        usecols=["IncidentNumber", "incident_year"],
        dtype={"IncidentNumber": str, "incident_year": str},
    )
    final_ids = set(final.loc[final["incident_year"].isin(["2021", "2022", "2023"]), "IncidentNumber"])
    office["in_2021_2023_valid_baseline_subset"] = office["IncidentNumber"].isin(final_ids)

    if VOA_LOOKUP.exists():
        voa = pd.read_csv(VOA_LOOKUP, dtype={"LSOA21CD": str})
        voa = voa[voa["building_group_final"].eq("office")].copy()
    else:
        voa = build_voa_lookup_from_zips()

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
    office["has_office_floor_area_proxy"] = office["avg_premises_floor_area_m2"].notna()
    office["building_size_estimation_tier"] = np.where(
        office["has_office_floor_area_proxy"],
        "UPRN identifies incident building; floor area uses VOA 2023 LSOA office-sector average premises proxy",
        "UPRN/coordinate may identify building, but no local building floor-area proxy matched",
    )

    buildings = (
        office[office["valid_uprn"]]
        .groupby("UPRN", dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            first_year=("CalYear", "min"),
            last_year=("CalYear", "max"),
            property_types=("PropertyType", lambda x: "; ".join(sorted(set(map(str, x)))[:6])),
            postcode_full=("Postcode_full", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            borough=("IncGeo_BoroughName", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            LSOA21CD=("LSOA21CD", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            median_easting=("Easting_m", "median"),
            median_northing=("Northing_m", "median"),
            median_latitude=("Latitude", "median"),
            median_longitude=("Longitude", "median"),
        )
        .reset_index()
        .sort_values("incident_count", ascending=False)
    )
    return office, buildings, voa


def make_outputs(office: pd.DataFrame, buildings: pd.DataFrame) -> dict[str, Path]:
    office = office.copy()
    office["affected_workers_high_density_9sqm"] = office["avg_premises_floor_area_m2"] / 9.0
    office["affected_workers_baseline_11_25sqm"] = office["avg_premises_floor_area_m2"] / 11.25
    office["affected_workers_low_density_13_5sqm"] = office["avg_premises_floor_area_m2"] / 13.5

    for label, col in [
        ("high_density", "affected_workers_high_density_9sqm"),
        ("baseline", "affected_workers_baseline_11_25sqm"),
        ("low_density", "affected_workers_low_density_13_5sqm"),
    ]:
        office[f"worker_person_hours_{label}"] = office[col] * office["disruption_hours"]
        office[f"productivity_loss_gbp_{label}_ashe_2025"] = (
            office[f"worker_person_hours_{label}"] * ASHE_HOURLY_VALUE_GBP
        )

    total = len(office)
    audit_rows = [
        ("total_office_incidents_2021_2023", total),
        ("office_incidents_with_valid_time_proxy", int(office["has_valid_time_proxy"].sum())),
        ("office_incidents_with_valid_uprn", int(office["valid_uprn"].sum())),
        ("office_incidents_with_valid_coordinates", int(office["has_coordinates"].sum())),
        ("office_incidents_with_lsoa_link", int(office["has_lsoa_link"].sum())),
        ("office_incidents_with_voa_floor_area_proxy", int(office["has_office_floor_area_proxy"].sum())),
        ("office_incidents_in_2021_2023_valid_baseline_subset", int(office["in_2021_2023_valid_baseline_subset"].sum())),
        ("unique_valid_uprn_buildings", int(office.loc[office["valid_uprn"], "UPRN"].astype(str).nunique())),
    ]
    audit = pd.DataFrame(audit_rows, columns=["metric", "value"])
    audit["percentage_of_total_office_incidents"] = np.where(
        audit["metric"].str.startswith("total") | audit["metric"].str.startswith("unique"),
        np.nan,
        (audit["value"] / total * 100).round(2) if total else np.nan,
    )

    match_summary = pd.DataFrame(
        [
            {
                "step": "Office incidents identified from non-dwelling records",
                "matched_records": total,
                "match_rate_pct": 100.0,
                "note": "Office class from existing building_group plus office-like PropertyType text.",
            },
            {
                "step": "Valid UPRN available",
                "matched_records": int(office["valid_uprn"].sum()),
                "match_rate_pct": round(office["valid_uprn"].mean() * 100, 2),
                "note": "Used as incident building/address identifier.",
            },
            {
                "step": "Coordinates available",
                "matched_records": int(office["has_coordinates"].sum()),
                "match_rate_pct": round(office["has_coordinates"].mean() * 100, 2),
                "note": "Can support future spatial join to GlobalBuildingAtlas if downloaded.",
            },
            {
                "step": "LSOA link available",
                "matched_records": int(office["has_lsoa_link"].sum()),
                "match_rate_pct": round(office["has_lsoa_link"].mean() * 100, 2),
                "note": "Reused existing spatial linkage from previous Group B workflow.",
            },
            {
                "step": "VOA office-sector floor-area proxy available",
                "matched_records": int(office["has_office_floor_area_proxy"].sum()),
                "match_rate_pct": round(office["has_office_floor_area_proxy"].mean() * 100, 2),
                "note": "LSOA office-sector average premises floor area, not UPRN-specific floor area.",
            },
        ]
    )

    estimate_cols = [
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
        "LSOA21CD",
        "LSOA21NM",
        "valid_uprn",
        "has_coordinates",
        "has_valid_time_proxy",
        "disruption_hours",
        "avg_premises_floor_area_m2",
        "building_size_estimation_tier",
        "affected_workers_high_density_9sqm",
        "affected_workers_baseline_11_25sqm",
        "affected_workers_low_density_13_5sqm",
        "worker_person_hours_high_density",
        "worker_person_hours_baseline",
        "worker_person_hours_low_density",
        "productivity_loss_gbp_high_density_ashe_2025",
        "productivity_loss_gbp_baseline_ashe_2025",
        "productivity_loss_gbp_low_density_ashe_2025",
    ]
    worker_estimates = office[estimate_cols].copy()

    scenarios = []
    for scenario, worker_col, ph_col, loss_col, density in [
        ("high_density_9sqm_per_worker", "affected_workers_high_density_9sqm", "worker_person_hours_high_density", "productivity_loss_gbp_high_density_ashe_2025", 9.0),
        ("baseline_11_25sqm_per_worker", "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "productivity_loss_gbp_baseline_ashe_2025", 11.25),
        ("low_density_13_5sqm_per_worker", "affected_workers_low_density_13_5sqm", "worker_person_hours_low_density", "productivity_loss_gbp_low_density_ashe_2025", 13.5),
    ]:
        valid = office[worker_col].notna() & office["disruption_hours"].notna()
        scenarios.append(
            {
                "scenario": scenario,
                "sqm_per_worker": density,
                "incident_count_with_estimate": int(valid.sum()),
                "mean_affected_workers": round(office.loc[valid, worker_col].mean(), 2),
                "median_affected_workers": round(office.loc[valid, worker_col].median(), 2),
                "total_worker_person_hours": round(office.loc[valid, ph_col].sum(), 2),
                "total_productivity_loss_gbp_ashe_2025": round(office.loc[valid, loss_col].sum(), 2),
                "hourly_labour_value_gbp": ASHE_HOURLY_VALUE_GBP,
                "hourly_labour_value_source": ASHE_SOURCE,
            }
        )
    scenario_df = pd.DataFrame(scenarios)

    top_cases = (
        worker_estimates.sort_values("worker_person_hours_baseline", ascending=False)
        .head(20)
        .copy()
    )

    paths = {
        "audit": OUTPUT_DIR / "06_office_incident_audit.csv",
        "match_summary": OUTPUT_DIR / "06_office_building_match_summary.csv",
        "worker_estimates": OUTPUT_DIR / "06_office_worker_estimates.csv",
        "productivity_scenarios": OUTPUT_DIR / "06_office_productivity_loss_scenarios.csv",
        "top_cases": OUTPUT_DIR / "06_office_top_cases.csv",
        "buildings": OUTPUT_DIR / "06_office_uprn_building_candidates.csv",
    }
    audit.to_csv(paths["audit"], index=False)
    match_summary.to_csv(paths["match_summary"], index=False)
    worker_estimates.to_csv(paths["worker_estimates"], index=False)
    scenario_df.to_csv(paths["productivity_scenarios"], index=False)
    top_cases.to_csv(paths["top_cases"], index=False)
    buildings.to_csv(paths["buildings"], index=False)

    return paths


def font(size: int, bold: bool = False):
    candidates = [
        "C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf",
        "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf",
    ]
    for item in candidates:
        if Path(item).exists():
            return ImageFont.truetype(item, size)
    return ImageFont.load_default()


def draw_worker_distribution(worker_estimates: pd.DataFrame, path: Path) -> None:
    values = worker_estimates["affected_workers_baseline_11_25sqm"].dropna()
    values = values[values >= 0]
    width, height = 1400, 850
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(34, True)
    label_font = font(20)
    small_font = font(16)
    draw.text((60, 35), "Office affected workers distribution", fill=(17, 24, 39), font=title_font)
    draw.text((60, 78), "Baseline scenario: VOA office LSOA average floor area / 11.25 sqm per worker", fill=(75, 85, 99), font=small_font)
    plot_x, plot_y, plot_w, plot_h = 90, 150, 1220, 560
    if values.empty:
        draw.text((plot_x, plot_y), "No values available", fill=(17, 24, 39), font=label_font)
        img.save(path)
        return
    upper = float(values.quantile(0.98))
    clipped = values.clip(upper=upper)
    counts, edges = np.histogram(clipped, bins=20)
    max_count = max(counts.max(), 1)
    bar_gap = 4
    bar_w = plot_w / len(counts)
    for i, count in enumerate(counts):
        x0 = plot_x + i * bar_w
        x1 = x0 + bar_w - bar_gap
        h = (count / max_count) * plot_h
        y0 = plot_y + plot_h - h
        draw.rectangle((x0, y0, x1, plot_y + plot_h), fill=(49, 130, 189))
    draw.line((plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h), fill=(17, 24, 39), width=2)
    draw.line((plot_x, plot_y, plot_x, plot_y + plot_h), fill=(17, 24, 39), width=2)
    draw.text((plot_x, plot_y + plot_h + 25), f"0", fill=(17, 24, 39), font=small_font)
    draw.text((plot_x + plot_w - 120, plot_y + plot_h + 25), f"{upper:,.0f}+ workers", fill=(17, 24, 39), font=small_font)
    draw.text((60, 760), f"Records with worker estimate: {len(values):,}. Values above the 98th percentile are clipped for readability.", fill=(75, 85, 99), font=small_font)
    img.save(path)


def draw_sensitivity_chart(scenarios: pd.DataFrame, path: Path) -> None:
    width, height = 1400, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    title_font = font(34, True)
    label_font = font(20)
    small_font = font(16)
    draw.text((60, 35), "Office productivity-loss sensitivity", fill=(17, 24, 39), font=title_font)
    draw.text((60, 78), "Total worker person-hours and illustrative ASHE 2025 productivity loss", fill=(75, 85, 99), font=small_font)
    labels = scenarios["scenario"].tolist()
    values = scenarios["total_worker_person_hours"].tolist()
    max_val = max(values) if values else 1
    x0, y0, bar_h, gap = 420, 160, 70, 55
    scale = 780 / max_val
    for i, (label, val) in enumerate(zip(labels, values)):
        y = y0 + i * (bar_h + gap)
        draw.text((60, y + 18), label.replace("_", " "), fill=(17, 24, 39), font=label_font)
        draw.rectangle((x0, y, x0 + val * scale, y + bar_h), fill=(49, 130, 189))
        draw.text((x0 + val * scale + 12, y + 20), f"{val:,.0f} worker-hours", fill=(17, 24, 39), font=small_font)
    draw.text((60, 670), f"Monetisation uses GBP {ASHE_HOURLY_VALUE_GBP:.2f}/hour as an illustrative ONS ASHE 2025 scenario, not a final dissertation valuation choice.", fill=(75, 85, 99), font=small_font)
    img.save(path)


def make_figures(paths: dict[str, Path]) -> dict[str, Path]:
    worker_estimates = pd.read_csv(paths["worker_estimates"])
    scenarios = pd.read_csv(paths["productivity_scenarios"])
    fig_paths = {
        "worker_distribution": OUTPUT_DIR / "06_office_worker_distribution.png",
        "sensitivity_chart": OUTPUT_DIR / "06_office_sensitivity_person_hours.png",
    }
    draw_worker_distribution(worker_estimates, fig_paths["worker_distribution"])
    draw_sensitivity_chart(scenarios, fig_paths["sensitivity_chart"])
    return fig_paths


def add_table(doc: Document, df: pd.DataFrame) -> None:
    table = doc.add_table(rows=1, cols=len(df.columns))
    table.style = "Table Grid"
    for i, col in enumerate(df.columns):
        run = table.rows[0].cells[i].paragraphs[0].add_run(str(col))
        run.bold = True
        run.font.size = Pt(8)
    for _, row in df.iterrows():
        cells = table.add_row().cells
        for i, col in enumerate(df.columns):
            value = row[col]
            if isinstance(value, float):
                text = f"{value:,.2f}"
            else:
                text = safe_str(value)
            run = cells[i].paragraphs[0].add_run(text)
            run.font.size = Pt(8)


def make_word_doc(paths: dict[str, Path], fig_paths: dict[str, Path]) -> None:
    audit = pd.read_csv(paths["audit"])
    match = pd.read_csv(paths["match_summary"])
    scenarios = pd.read_csv(paths["productivity_scenarios"])
    top_cases = pd.read_csv(paths["top_cases"])

    doc = Document()
    styles = doc.styles
    styles["Normal"].font.name = "Calibri"
    styles["Normal"].font.size = Pt(11)
    for section in doc.sections:
        section.top_margin = Inches(1)
        section.bottom_margin = Inches(1)
        section.left_margin = Inches(1)
        section.right_margin = Inches(1)

    doc.add_heading("Office UPRN Productivity-loss Prototype", level=0)
    doc.add_paragraph("Supervisor review summary. Prepared as an office-only non-dwelling route.")

    doc.add_heading("1. Objective", level=1)
    doc.add_paragraph(
        "This document summarises a refined office-only non-dwelling productivity-loss prototype. "
        "The aim is to demonstrate a defensible route for estimating affected office workers more specifically than an LSOA workplace-population proxy alone. "
        "The workflow combines incident-level duration, UPRN/building-linkage diagnostics, an office floor-area proxy, employment-density sensitivity scenarios, and worker person-hours."
    )

    doc.add_heading("2. Data sources used", level=1)
    doc.add_paragraph("Local files actually used:")
    for item in [
        str(NON_DWELLING),
        str(TIME_PROXY),
        str(FINAL_VALID),
        str(GROUPB_LSOA),
        str(VOA_LOOKUP if VOA_LOOKUP.exists() else VOA_FLOORSPACE_ZIP),
        str(VOA_STOCK_ZIP),
    ]:
        doc.add_paragraph(item, style="List Bullet")
    doc.add_paragraph("External sources actually used or referenced:")
    for item in [
        "GDS/OS UPRN rationale: https://gdsgeospatial.blog.gov.uk/2026/01/23/unlocking-better-outcomes-the-power-of-uprns-in-linking-data/",
        "VOA 2023 business floorspace and stock-of-properties LSOA tables, used locally from downloaded GOV.UK files.",
        f"{ASHE_SOURCE} Source: {ASHE_URL}",
        "GlobalBuildingAtlas was considered as the next route for footprint/height-derived building floor area, but no local London extract was available in the current project folder.",
        "Google Open Buildings was considered but excluded for the London prototype because the project site states coverage is focused on Africa, South Asia, South-East Asia, Latin America and the Caribbean rather than the UK.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("3. Estimation logic", level=1)
    doc.add_paragraph(
        "Office incidents were identified from the existing non-dwelling classification, using records with building_group equal to office plus office-like property-type text. "
        "The included records were restricted to 2021-2023 so they can use the existing incident duration workflow."
    )
    doc.add_paragraph(
        "UPRN is used as the incident-specific building/address identifier. Coordinates and LSOA links are audited to show whether a future spatial join to building geometry is feasible. "
        "In this prototype, no GlobalBuildingAtlas local extract is available, so the implemented building-size route uses VOA 2023 LSOA office-sector average premises floor area."
    )
    doc.add_paragraph(
        "Affected workers are estimated from floor area using three office employment-density scenarios: 9 sqm per worker, 11.25 sqm per worker, and 13.5 sqm per worker. "
        "The preferred baseline is 11.25 sqm per worker."
    )
    doc.add_paragraph(
        "Disruption hours are calculated as incident_baseline_disruption_time_sec divided by 3600. "
        "Worker person-hours are affected workers multiplied by disruption hours. "
        "An illustrative productivity-loss scenario multiplies worker person-hours by the ONS ASHE 2025 hourly value of GBP 19.67, but this monetisation basis should be confirmed with the supervisor."
    )

    doc.add_heading("4. Key results", level=1)
    add_table(doc, audit)
    doc.add_paragraph(f"【插入表：06_office_incident_audit.csv，路径：{paths['audit']}】")
    add_table(doc, match)
    doc.add_paragraph(f"【插入表：06_office_building_match_summary.csv，路径：{paths['match_summary']}】")
    add_table(doc, scenarios)
    doc.add_paragraph(f"【插入表：06_office_productivity_loss_scenarios.csv，路径：{paths['productivity_scenarios']}】")
    doc.add_paragraph(f"【插入图：06_office_worker_distribution.png，路径：{fig_paths['worker_distribution']}】")
    doc.add_paragraph(f"【插入图：06_office_sensitivity_person_hours.png，路径：{fig_paths['sensitivity_chart']}】")
    doc.add_paragraph(f"【插入表：06_office_top_cases.csv，路径：{paths['top_cases']}】")
    top_view = top_cases[
        [
            "IncidentNumber",
            "PropertyType",
            "UPRN",
            "Postcode_full",
            "disruption_hours",
            "affected_workers_baseline_11_25sqm",
            "worker_person_hours_baseline",
            "productivity_loss_gbp_baseline_ashe_2025",
        ]
    ].head(10)
    add_table(doc, top_view)

    doc.add_heading("5. Main limitations", level=1)
    for item in [
        "The implemented floor area is not yet UPRN-specific. It is an LSOA office-sector average premises floor-area proxy from VOA 2023.",
        "UPRN linkage is strong for identifying incident addresses/buildings, but true building geometry still requires EPC, VOA hereditament data, or GlobalBuildingAtlas.",
        "The ONS ASHE hourly value is an illustrative 2025 UK-wide full-time median hourly earnings measure. It is not yet a final London office-sector valuation.",
        "No time-of-day office occupancy factor is applied in this prototype.",
        "False-alarm fee recovery, shutdown costs, presenteeism, and injury-related absenteeism are not included in the main calculation.",
    ]:
        doc.add_paragraph(item, style="List Bullet")

    doc.add_heading("6. Questions to confirm with supervisor", level=1)
    questions = [
        (
            "Q1. Is it acceptable to focus first on an office-only refined route before extending to other non-dwelling categories?",
            "My current view: this is the most defensible starting point because office incidents are easier to translate into affected workers using floor area and employment density assumptions.",
        ),
        (
            "Q2. Is the UPRN/building-linkage route acceptable as a basis for estimating affected workers?",
            "My current view: yes, because it is more incident-specific than using LSOA workplace population alone, but the quality depends on match rates and building geometry quality.",
        ),
        (
            "Q3. Which office employment density assumption should be used as the baseline?",
            "My current view: 11.25 sqm per worker is a sensible middle baseline, with 9 and 13.5 used as sensitivity bounds.",
        ),
        (
            "Q4. For monetisation, should hourly labour value come from ONS earnings, DfT business VOT, or should the notebook stay at person-hours burden for now?",
            "My current view: person-hours burden is the safest current output, and monetisation can be added once the valuation basis is agreed.",
        ),
        (
            "Q5. Should false-alarm fee recovery and shutdown costs be included now or treated as later extensions?",
            "My current view: they should be treated as secondary or sensitivity components rather than part of the main refined office estimate.",
        ),
        (
            "Q6. Should presenteeism and injury-related absenteeism be excluded from the main model for now?",
            "My current view: yes, unless a credible evidence base can be found; otherwise they should remain optional scenario extensions only.",
        ),
    ]
    for q, view in questions:
        doc.add_paragraph(q).runs[0].bold = True
        doc.add_paragraph(view)

    doc.save(DOCX_PATH)


def md_cell(text: str) -> dict:
    return {"cell_type": "markdown", "metadata": {}, "source": text.splitlines(True)}


def code_cell(code: str) -> dict:
    return {"cell_type": "code", "execution_count": None, "metadata": {}, "outputs": [], "source": code.splitlines(True)}


def make_notebook() -> None:
    notebook_source = r'''
from pathlib import Path
import numpy as np
import pandas as pd
from zipfile import ZipFile
from PIL import Image, ImageDraw, ImageFont

PROJECT_DIR = Path(r"F:\dissertation_fire_disruption")
OUTPUT_DIR = PROJECT_DIR / "outputs" / "office_productivity_loss"
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

NON_DWELLING = PROJECT_DIR / "data_processed" / "non_dwelling_classified.csv"
TIME_PROXY = PROJECT_DIR / "data_processed" / "incident_level_time_proxy_full.csv"
FINAL_VALID = PROJECT_DIR / "data_processed" / "final_valid_baseline_analysis_table.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"
VOA_LOOKUP = PROJECT_DIR / "outputs" / "population_feasibility" / "voa_2023_lsoa_sector_avg_floor_area.csv"

ASHE_HOURLY_VALUE_GBP = 19.67
ASHE_SOURCE = "ONS ASHE 2025 median hourly earnings excluding overtime for full-time employees"

def valid_uprn(series):
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])

def has_coordinates(df):
    return (
        df[["Easting_m", "Northing_m"]].notna().all(axis=1)
        | df[["Latitude", "Longitude"]].notna().all(axis=1)
        | df[["Easting_rounded", "Northing_rounded"]].notna().all(axis=1)
    )
'''

    load_code = r'''
needed_cols = [
    "IncidentNumber", "DateOfCall", "CalYear", "HourOfCall", "IncidentGroup",
    "StopCodeDescription", "PropertyCategory", "PropertyType", "AddressQualifier",
    "Postcode_full", "Postcode_district", "UPRN", "USRN", "IncGeo_BoroughName",
    "Easting_m", "Northing_m", "Easting_rounded", "Northing_rounded",
    "Latitude", "Longitude", "PropertyType_clean", "main_group", "building_group",
]
nonres = pd.read_csv(NON_DWELLING, usecols=lambda c: c in needed_cols, dtype={"IncidentNumber": str})
time_proxy = pd.read_csv(TIME_PROXY, usecols=["IncidentNumber", "incident_baseline_disruption_time_sec"], dtype={"IncidentNumber": str})
final_valid = pd.read_csv(FINAL_VALID, usecols=["IncidentNumber", "incident_year"], dtype={"IncidentNumber": str, "incident_year": str})
lsoa_lookup = pd.read_csv(GROUPB_LSOA, usecols=["IncidentNumber", "LSOA21CD", "LSOA21NM"], dtype={"IncidentNumber": str, "LSOA21CD": str}).drop_duplicates("IncidentNumber")

print("Available non-dwelling columns:")
print(nonres.columns.tolist())
print("\nTime proxy columns:", time_proxy.columns.tolist())
print("Rows in non-dwelling records:", len(nonres))
print("Rows in time proxy:", len(time_proxy))
print("Rows in existing LSOA lookup:", len(lsoa_lookup))
'''

    identify_code = r'''
nonres["PropertyType_clean"] = nonres["PropertyType"].astype(str).str.strip().str.lower()
office_mask = (
    nonres["building_group"].astype(str).str.lower().eq("office")
    | nonres["PropertyType_clean"].str.contains("office|bank/building society|call centre", na=False)
)
office = nonres[office_mask & nonres["CalYear"].isin([2021, 2022, 2023])].copy()
office["valid_uprn"] = valid_uprn(office["UPRN"])
office["has_coordinates"] = has_coordinates(office)
office = office.merge(time_proxy, on="IncidentNumber", how="left")
office["has_valid_time_proxy"] = office["incident_baseline_disruption_time_sec"].notna()
office["disruption_hours"] = office["incident_baseline_disruption_time_sec"] / 3600
office = office.merge(lsoa_lookup, on="IncidentNumber", how="left")
office["has_lsoa_link"] = office["LSOA21CD"].notna()
final_ids = set(final_valid.loc[final_valid["incident_year"].isin(["2021", "2022", "2023"]), "IncidentNumber"])
office["in_2021_2023_valid_baseline_subset"] = office["IncidentNumber"].isin(final_ids)

included_types = (
    office["PropertyType"].value_counts(dropna=False).reset_index()
)
included_types.columns = ["PropertyType", "count"]
print("Total office incidents, 2021-2023:", len(office))
print("Valid time proxy:", int(office["has_valid_time_proxy"].sum()))
print("Valid UPRN:", int(office["valid_uprn"].sum()))
print("Valid coordinates:", int(office["has_coordinates"].sum()))
print("In 2021-2023 valid baseline subset:", int(office["in_2021_2023_valid_baseline_subset"].sum()))
included_types.head(20)
'''

    linkage_code = r'''
office_buildings = (
    office[office["valid_uprn"]]
    .groupby("UPRN", dropna=False)
    .agg(
        incident_count=("IncidentNumber", "size"),
        first_year=("CalYear", "min"),
        last_year=("CalYear", "max"),
        property_types=("PropertyType", lambda x: "; ".join(sorted(set(map(str, x)))[:6])),
        postcode_full=("Postcode_full", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
        borough=("IncGeo_BoroughName", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
        LSOA21CD=("LSOA21CD", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
        median_easting=("Easting_m", "median"),
        median_northing=("Northing_m", "median"),
        median_latitude=("Latitude", "median"),
        median_longitude=("Longitude", "median"),
    )
    .reset_index()
    .sort_values("incident_count", ascending=False)
)
print("Unique valid UPRN office buildings:", len(office_buildings))
office_buildings.head(10)
'''

    area_code = r'''
voa = pd.read_csv(VOA_LOOKUP, dtype={"LSOA21CD": str})
voa_office = voa[voa["building_group_final"].eq("office")].copy()
office = office.merge(
    voa_office[[
        "LSOA21CD", "voa_sector_for_lfb_group", "voa_floorspace_m2_2023",
        "voa_property_count_2023", "avg_premises_floor_area_m2"
    ]],
    on="LSOA21CD",
    how="left",
)
office["has_office_floor_area_proxy"] = office["avg_premises_floor_area_m2"].notna()
office["building_size_estimation_tier"] = np.where(
    office["has_office_floor_area_proxy"],
    "UPRN identifies incident building; floor area uses VOA 2023 LSOA office-sector average premises proxy",
    "UPRN/coordinate may identify building, but no local building floor-area proxy matched",
)
print("Office incidents with VOA floor-area proxy:", int(office["has_office_floor_area_proxy"].sum()))
print("Coverage:", round(office["has_office_floor_area_proxy"].mean() * 100, 2), "%")
office[["IncidentNumber", "UPRN", "LSOA21CD", "avg_premises_floor_area_m2", "building_size_estimation_tier"]].head()
'''

    worker_code = r'''
office["affected_workers_high_density_9sqm"] = office["avg_premises_floor_area_m2"] / 9.0
office["affected_workers_baseline_11_25sqm"] = office["avg_premises_floor_area_m2"] / 11.25
office["affected_workers_low_density_13_5sqm"] = office["avg_premises_floor_area_m2"] / 13.5

for label, col in [
    ("high_density", "affected_workers_high_density_9sqm"),
    ("baseline", "affected_workers_baseline_11_25sqm"),
    ("low_density", "affected_workers_low_density_13_5sqm"),
]:
    office[f"worker_person_hours_{label}"] = office[col] * office["disruption_hours"]
    office[f"productivity_loss_gbp_{label}_ashe_2025"] = office[f"worker_person_hours_{label}"] * ASHE_HOURLY_VALUE_GBP

office[[
    "IncidentNumber", "PropertyType", "UPRN", "disruption_hours",
    "avg_premises_floor_area_m2", "affected_workers_baseline_11_25sqm",
    "worker_person_hours_baseline", "productivity_loss_gbp_baseline_ashe_2025"
]].head()
'''

    save_code = r'''
total = len(office)
audit = pd.DataFrame([
    ("total_office_incidents_2021_2023", total),
    ("office_incidents_with_valid_time_proxy", int(office["has_valid_time_proxy"].sum())),
    ("office_incidents_with_valid_uprn", int(office["valid_uprn"].sum())),
    ("office_incidents_with_valid_coordinates", int(office["has_coordinates"].sum())),
    ("office_incidents_with_lsoa_link", int(office["has_lsoa_link"].sum())),
    ("office_incidents_with_voa_floor_area_proxy", int(office["has_office_floor_area_proxy"].sum())),
    ("office_incidents_in_2021_2023_valid_baseline_subset", int(office["in_2021_2023_valid_baseline_subset"].sum())),
    ("unique_valid_uprn_buildings", int(office.loc[office["valid_uprn"], "UPRN"].astype(str).nunique())),
], columns=["metric", "value"])
audit["percentage_of_total_office_incidents"] = np.where(
    audit["metric"].str.startswith("total") | audit["metric"].str.startswith("unique"),
    np.nan,
    (audit["value"] / total * 100).round(2)
)

match_summary = pd.DataFrame([
    {"step": "Office incidents identified from non-dwelling records", "matched_records": total, "match_rate_pct": 100.0, "note": "Office class from existing building_group plus office-like PropertyType text."},
    {"step": "Valid UPRN available", "matched_records": int(office["valid_uprn"].sum()), "match_rate_pct": round(office["valid_uprn"].mean() * 100, 2), "note": "Used as incident building/address identifier."},
    {"step": "Coordinates available", "matched_records": int(office["has_coordinates"].sum()), "match_rate_pct": round(office["has_coordinates"].mean() * 100, 2), "note": "Can support future spatial join to GlobalBuildingAtlas if downloaded."},
    {"step": "LSOA link available", "matched_records": int(office["has_lsoa_link"].sum()), "match_rate_pct": round(office["has_lsoa_link"].mean() * 100, 2), "note": "Reused existing spatial linkage from previous Group B workflow."},
    {"step": "VOA office-sector floor-area proxy available", "matched_records": int(office["has_office_floor_area_proxy"].sum()), "match_rate_pct": round(office["has_office_floor_area_proxy"].mean() * 100, 2), "note": "LSOA office-sector average premises floor area, not UPRN-specific floor area."},
])

estimate_cols = [
    "IncidentNumber", "DateOfCall", "CalYear", "IncidentGroup", "StopCodeDescription",
    "PropertyType", "UPRN", "Postcode_full", "Postcode_district", "IncGeo_BoroughName",
    "LSOA21CD", "LSOA21NM", "valid_uprn", "has_coordinates", "has_valid_time_proxy",
    "disruption_hours", "avg_premises_floor_area_m2", "building_size_estimation_tier",
    "affected_workers_high_density_9sqm", "affected_workers_baseline_11_25sqm",
    "affected_workers_low_density_13_5sqm", "worker_person_hours_high_density",
    "worker_person_hours_baseline", "worker_person_hours_low_density",
    "productivity_loss_gbp_high_density_ashe_2025",
    "productivity_loss_gbp_baseline_ashe_2025",
    "productivity_loss_gbp_low_density_ashe_2025",
]
worker_estimates = office[estimate_cols].copy()

scenario_rows = []
for scenario, worker_col, ph_col, loss_col, density in [
    ("high_density_9sqm_per_worker", "affected_workers_high_density_9sqm", "worker_person_hours_high_density", "productivity_loss_gbp_high_density_ashe_2025", 9.0),
    ("baseline_11_25sqm_per_worker", "affected_workers_baseline_11_25sqm", "worker_person_hours_baseline", "productivity_loss_gbp_baseline_ashe_2025", 11.25),
    ("low_density_13_5sqm_per_worker", "affected_workers_low_density_13_5sqm", "worker_person_hours_low_density", "productivity_loss_gbp_low_density_ashe_2025", 13.5),
]:
    valid = office[worker_col].notna() & office["disruption_hours"].notna()
    scenario_rows.append({
        "scenario": scenario,
        "sqm_per_worker": density,
        "incident_count_with_estimate": int(valid.sum()),
        "mean_affected_workers": round(office.loc[valid, worker_col].mean(), 2),
        "median_affected_workers": round(office.loc[valid, worker_col].median(), 2),
        "total_worker_person_hours": round(office.loc[valid, ph_col].sum(), 2),
        "total_productivity_loss_gbp_ashe_2025": round(office.loc[valid, loss_col].sum(), 2),
        "hourly_labour_value_gbp": ASHE_HOURLY_VALUE_GBP,
        "hourly_labour_value_source": ASHE_SOURCE,
    })
scenario_df = pd.DataFrame(scenario_rows)
top_cases = worker_estimates.sort_values("worker_person_hours_baseline", ascending=False).head(20)

paths = {
    "audit": OUTPUT_DIR / "06_office_incident_audit.csv",
    "match_summary": OUTPUT_DIR / "06_office_building_match_summary.csv",
    "worker_estimates": OUTPUT_DIR / "06_office_worker_estimates.csv",
    "productivity_scenarios": OUTPUT_DIR / "06_office_productivity_loss_scenarios.csv",
    "top_cases": OUTPUT_DIR / "06_office_top_cases.csv",
    "buildings": OUTPUT_DIR / "06_office_uprn_building_candidates.csv",
}
audit.to_csv(paths["audit"], index=False)
match_summary.to_csv(paths["match_summary"], index=False)
worker_estimates.to_csv(paths["worker_estimates"], index=False)
scenario_df.to_csv(paths["productivity_scenarios"], index=False)
top_cases.to_csv(paths["top_cases"], index=False)
office_buildings.to_csv(paths["buildings"], index=False)

for name, path in paths.items():
    print(name, "->", path)
scenario_df
'''

    plot_code = r'''
def get_font(size, bold=False):
    for item in ["C:/Windows/Fonts/arialbd.ttf" if bold else "C:/Windows/Fonts/arial.ttf", "C:/Windows/Fonts/calibrib.ttf" if bold else "C:/Windows/Fonts/calibri.ttf"]:
        if Path(item).exists():
            return ImageFont.truetype(item, size)
    return ImageFont.load_default()

def draw_worker_distribution(worker_estimates, path):
    values = worker_estimates["affected_workers_baseline_11_25sqm"].dropna()
    values = values[values >= 0]
    width, height = 1400, 850
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "Office affected workers distribution", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Baseline scenario: VOA office LSOA average floor area / 11.25 sqm per worker", fill=(75, 85, 99), font=get_font(16))
    plot_x, plot_y, plot_w, plot_h = 90, 150, 1220, 560
    upper = float(values.quantile(0.98)) if len(values) else 1
    clipped = values.clip(upper=upper)
    counts, edges = np.histogram(clipped, bins=20)
    max_count = max(counts.max(), 1)
    bar_w = plot_w / len(counts)
    for i, count in enumerate(counts):
        h = (count / max_count) * plot_h
        x0 = plot_x + i * bar_w
        draw.rectangle((x0, plot_y + plot_h - h, x0 + bar_w - 4, plot_y + plot_h), fill=(49, 130, 189))
    draw.line((plot_x, plot_y + plot_h, plot_x + plot_w, plot_y + plot_h), fill=(17, 24, 39), width=2)
    draw.line((plot_x, plot_y, plot_x, plot_y + plot_h), fill=(17, 24, 39), width=2)
    draw.text((plot_x, plot_y + plot_h + 25), "0", fill=(17, 24, 39), font=get_font(16))
    draw.text((plot_x + plot_w - 125, plot_y + plot_h + 25), f"{upper:,.0f}+ workers", fill=(17, 24, 39), font=get_font(16))
    draw.text((60, 760), f"Records with worker estimate: {len(values):,}. Values above the 98th percentile are clipped for readability.", fill=(75, 85, 99), font=get_font(16))
    img.save(path)

def draw_sensitivity_chart(scenarios, path):
    width, height = 1400, 760
    img = Image.new("RGB", (width, height), "white")
    draw = ImageDraw.Draw(img)
    draw.text((60, 35), "Office productivity-loss sensitivity", fill=(17, 24, 39), font=get_font(34, True))
    draw.text((60, 78), "Total worker person-hours and illustrative ASHE 2025 productivity loss", fill=(75, 85, 99), font=get_font(16))
    labels = scenarios["scenario"].tolist()
    values = scenarios["total_worker_person_hours"].tolist()
    max_val = max(values) if values else 1
    x0, y0, bar_h, gap = 420, 160, 70, 55
    scale = 780 / max_val
    for i, (label, val) in enumerate(zip(labels, values)):
        y = y0 + i * (bar_h + gap)
        draw.text((60, y + 18), label.replace("_", " "), fill=(17, 24, 39), font=get_font(20))
        draw.rectangle((x0, y, x0 + val * scale, y + bar_h), fill=(49, 130, 189))
        draw.text((x0 + val * scale + 12, y + 20), f"{val:,.0f} worker-hours", fill=(17, 24, 39), font=get_font(16))
    draw.text((60, 670), f"Monetisation uses GBP {ASHE_HOURLY_VALUE_GBP:.2f}/hour as an illustrative ONS ASHE 2025 scenario, not a final dissertation valuation choice.", fill=(75, 85, 99), font=get_font(16))
    img.save(path)

fig_worker = OUTPUT_DIR / "06_office_worker_distribution.png"
fig_sensitivity = OUTPUT_DIR / "06_office_sensitivity_person_hours.png"
draw_worker_distribution(worker_estimates, fig_worker)
draw_sensitivity_chart(scenario_df, fig_sensitivity)
print("Saved figures:")
print(fig_worker)
print(fig_sensitivity)
'''

    cells = [
        md_cell("# 06 Office UPRN Productivity-loss Prototype\n\nThis notebook builds an office-only non-dwelling productivity-loss route for supervisor review. It focuses on affected office workers, incident duration, worker person-hours, and an illustrative productivity-loss scenario."),
        md_cell("## Section 1. Load and audit available data\n\nThe workflow uses local processed files first: non-dwelling classification, incident-level time proxy, final valid baseline table, existing LSOA linkage, and VOA 2023 office-sector floorspace outputs."),
        code_cell(notebook_source),
        code_cell(load_code),
        md_cell("## Section 2. Identify office incidents\n\nOffice incidents are identified using the existing `building_group == office` classification plus office-like `PropertyType` text. The subset is restricted to 2021-2023."),
        code_cell(identify_code),
        md_cell("## Section 3. Build a refined office building-linkage route\n\nUPRN is used as the building/address identifier. Coordinates are retained for future spatial joins to building polygons. GlobalBuildingAtlas is not implemented here because no local London extract is available in the project folder."),
        code_cell(linkage_code),
        md_cell("## Section 4. Estimate office floor area / building size\n\nThe implemented prototype uses VOA 2023 LSOA office-sector average premises floor area. This is a transparent fallback: it is more specific than LSOA workplace population, but it is not yet UPRN-specific building floor area."),
        code_cell(area_code),
        md_cell("## Section 5. Estimate affected workers\n\nAffected workers are estimated with three office employment-density scenarios: 9, 11.25 and 13.5 square metres per worker. Baseline is 11.25 sqm per worker."),
        code_cell(worker_code),
        md_cell("## Section 6-7. Compute productivity-loss-ready outputs and save tables\n\nThe notebook computes disruption hours, affected workers, worker person-hours, and an illustrative ASHE 2025 productivity-loss scenario. CSV outputs are saved to `outputs/office_productivity_loss`."),
        code_cell(save_code),
        md_cell("## Section 8. Supervisor-ready figures\n\nThe figures show the baseline affected-worker distribution and sensitivity across employment-density assumptions."),
        code_cell(plot_code),
        md_cell("## Interpretation\n\nThis is a working office-only prototype. The strongest implemented step is the UPRN/time/LSOA linkage and the transparent office floor-area proxy. The main unresolved improvement is replacing VOA LSOA average premises area with UPRN-specific building floor area from EPC, VOA hereditament records, or GlobalBuildingAtlas."),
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
    office, buildings, _ = load_office_data()
    paths = make_outputs(office, buildings)
    fig_paths = make_figures(paths)
    make_word_doc(paths, fig_paths)
    make_notebook()

    print("FINAL CHECKLIST")
    print("notebook:", NOTEBOOK_PATH)
    print("word_document:", DOCX_PATH)
    print("csv_outputs:")
    for path in paths.values():
        print(" -", path)
    print("figure_outputs:")
    for path in fig_paths.values():
        print(" -", path)
    print("unresolved_blockers:")
    print(" - No local GlobalBuildingAtlas London extract was found; true UPRN-specific footprint/height floor area remains a next step.")
    print(" - Google Open Buildings is documented as excluded for London/UK prototype coverage.")
    print(" - ASHE 2025 hourly value is included as an illustrative scenario; final monetisation basis should be confirmed.")


if __name__ == "__main__":
    main()
