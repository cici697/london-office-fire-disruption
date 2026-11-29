from __future__ import annotations

from pathlib import Path
from zipfile import ZipFile

import numpy as np
import pandas as pd


PROJECT_DIR = Path(__file__).resolve().parents[1]
OUT_DIR = PROJECT_DIR / "outputs" / "population_feasibility"
VOA_DIR = PROJECT_DIR / "data_raw" / "VOA"
FLOORSPACE_ZIP = VOA_DIR / "NDR_Business_Floorspace_Tables_MSOA_LSOA_2023.zip"
STOCK_ZIP = VOA_DIR / "NDR_Stock_of_Properties_Tables_MSOA_LSOA_2023.zip"

FIRE_FEASIBILITY = OUT_DIR / "fire_nonres_2021_2023_feasibility_records.csv"
ALL_FEASIBILITY = OUT_DIR / "all_nonres_2021_2023_feasibility_records.csv"
GROUPB_LSOA = PROJECT_DIR / "data_processed" / "groupB_with_workplace_population_proxy.csv"


VOA_SECTOR_FILES = {
    "retail": ("table_FS_OA2_1.csv", "table_SOP_OA2_1.csv", "VOA retail sector"),
    "office": ("table_FS_OA3_1.csv", "table_SOP_OA3_1.csv", "VOA office sector"),
    "industrial": ("table_FS_OA4_1.csv", "table_SOP_OA4_1.csv", "VOA industrial sector"),
    "food_drink": ("table_FS_OA5_1.csv", "table_SOP_OA5_1.csv", "VOA other sector used as closest available sector for food/drink"),
}


def read_voa_table(zip_path: Path, filename: str, code_col: str, name_col: str) -> pd.DataFrame:
    with ZipFile(zip_path) as z:
        with z.open(filename) as f:
            df = pd.read_csv(f, dtype=str)
    out = df[[code_col, name_col, "geography" if "geography" in df.columns else "geographical_level_presented", "2023"]].copy()
    out.columns = ["LSOA21CD", "LSOA21NM", "geography", "value_2023"]
    out["value_2023"] = (
        out["value_2023"].astype(str).str.replace(",", "", regex=False).replace("nan", np.nan)
    )
    out["value_2023"] = pd.to_numeric(out["value_2023"], errors="coerce")
    out = out[out["LSOA21CD"].astype(str).str.startswith("E01")].copy()
    return out


def build_voa_lookup() -> pd.DataFrame:
    rows = []
    for lfb_group, (fs_file, stock_file, sector_label) in VOA_SECTOR_FILES.items():
        fs = read_voa_table(FLOORSPACE_ZIP, fs_file, "ons_code", "ons_name")
        stock = read_voa_table(STOCK_ZIP, stock_file, "ons_area_codes", "ons_names")
        merged = fs.merge(stock, on=["LSOA21CD", "LSOA21NM"], suffixes=("_floorspace", "_count"))
        merged["voa_sector_for_lfb_group"] = sector_label
        merged["building_group_final"] = lfb_group
        # VOA floorspace table stores floorspace in thousand square metres.
        merged["voa_floorspace_m2_2023"] = merged["value_2023_floorspace"] * 1000
        merged["voa_property_count_2023"] = merged["value_2023_count"]
        merged["avg_premises_floor_area_m2"] = (
            merged["voa_floorspace_m2_2023"] / merged["voa_property_count_2023"]
        )
        merged.loc[
            (merged["voa_property_count_2023"] <= 0)
            | (merged["voa_floorspace_m2_2023"] <= 0)
            | (merged["avg_premises_floor_area_m2"] <= 0),
            "avg_premises_floor_area_m2",
        ] = np.nan
        rows.append(
            merged[
                [
                    "LSOA21CD",
                    "LSOA21NM",
                    "building_group_final",
                    "voa_sector_for_lfb_group",
                    "voa_floorspace_m2_2023",
                    "voa_property_count_2023",
                    "avg_premises_floor_area_m2",
                ]
            ]
        )
    return pd.concat(rows, ignore_index=True)


def m2_per_person(row: pd.Series) -> float:
    group = row["building_group_final"]
    prop = str(row.get("PropertyType", "")).lower()
    if group == "food_drink":
        return 1.0
    if group == "retail":
        return 2.0
    if group == "office":
        return 12.0
    if group == "industrial":
        if "warehouse" in prop or "storage" in prop:
            return 70.0
        return 36.0
    return np.nan


def estimate(scope_path: Path, scope_name: str, voa_lookup: pd.DataFrame, lsoa_lookup: pd.DataFrame) -> pd.DataFrame:
    df = pd.read_csv(scope_path)
    tier1 = df[df["building_group_final"].isin(VOA_SECTOR_FILES.keys())].copy()
    tier1 = tier1.merge(
        lsoa_lookup[["IncidentNumber", "LSOA21CD", "LSOA21NM"]],
        on="IncidentNumber",
        how="left",
        suffixes=("", "_from_existing_spatial_join"),
    )
    tier1 = tier1.merge(
        voa_lookup,
        on=["LSOA21CD", "building_group_final"],
        how="left",
        suffixes=("", "_voa"),
    )
    if "LSOA21NM_voa" in tier1.columns:
        tier1["LSOA21NM"] = tier1["LSOA21NM"].fillna(tier1["LSOA21NM_voa"])
    tier1["m2_per_person_no_time_factor"] = tier1.apply(m2_per_person, axis=1)
    tier1["affected_population_estimate_no_time_factor"] = (
        tier1["avg_premises_floor_area_m2"] / tier1["m2_per_person_no_time_factor"]
    )
    tier1.loc[
        tier1["affected_population_estimate_no_time_factor"] <= 0,
        "affected_population_estimate_no_time_factor",
    ] = np.nan
    tier1["population_estimate_method"] = (
        "VOA 2023 LSOA-sector average premises floor area / use-specific m2 per person; no time factor"
    )
    tier1["scope"] = scope_name
    return tier1


def summarize(est: pd.DataFrame, scope_name: str) -> pd.DataFrame:
    usable = est["affected_population_estimate_no_time_factor"].notna()
    rows = []
    for group, temp in est.groupby("building_group_final"):
        pop = temp["affected_population_estimate_no_time_factor"]
        rows.append(
            {
                "scope": scope_name,
                "building_group_final": group,
                "tier1_incident_count": len(temp),
                "population_estimate_count": int(pop.notna().sum()),
                "population_estimate_coverage_pct": round(pop.notna().mean() * 100, 2),
                "mean_population_no_time_factor": round(pop.mean(), 1),
                "median_population_no_time_factor": round(pop.median(), 1),
                "p25_population_no_time_factor": round(pop.quantile(0.25), 1),
                "p75_population_no_time_factor": round(pop.quantile(0.75), 1),
                "min_population_no_time_factor": round(pop.min(), 1),
                "max_population_no_time_factor": round(pop.max(), 1),
            }
        )
    total_pop = est.loc[usable, "affected_population_estimate_no_time_factor"]
    rows.append(
        {
            "scope": scope_name,
            "building_group_final": "TIER1_TOTAL",
            "tier1_incident_count": len(est),
            "population_estimate_count": int(total_pop.notna().sum()),
            "population_estimate_coverage_pct": round(total_pop.notna().sum() / len(est) * 100, 2),
            "mean_population_no_time_factor": round(total_pop.mean(), 1),
            "median_population_no_time_factor": round(total_pop.median(), 1),
            "p25_population_no_time_factor": round(total_pop.quantile(0.25), 1),
            "p75_population_no_time_factor": round(total_pop.quantile(0.75), 1),
            "min_population_no_time_factor": round(total_pop.min(), 1),
            "max_population_no_time_factor": round(total_pop.max(), 1),
        }
    )
    return pd.DataFrame(rows)


def main() -> None:
    voa_lookup = build_voa_lookup()
    voa_lookup.to_csv(OUT_DIR / "voa_2023_lsoa_sector_avg_floor_area.csv", index=False)

    lsoa_lookup = pd.read_csv(
        GROUPB_LSOA,
        usecols=["IncidentNumber", "LSOA21CD", "LSOA21NM"],
        dtype={"IncidentNumber": str, "LSOA21CD": str, "LSOA21NM": str},
    ).drop_duplicates("IncidentNumber")

    fire_est = estimate(FIRE_FEASIBILITY, "fire_nonres_2021_2023", voa_lookup, lsoa_lookup)
    all_est = estimate(ALL_FEASIBILITY, "all_nonres_2021_2023", voa_lookup, lsoa_lookup)

    fire_summary = summarize(fire_est, "fire_nonres_2021_2023")
    all_summary = summarize(all_est, "all_nonres_2021_2023")
    summary = pd.concat([fire_summary, all_summary], ignore_index=True)

    keep_cols = [
        "scope",
        "IncidentNumber",
        "CalYear",
        "IncidentGroup",
        "PropertyType",
        "building_group_final",
        "UPRN",
        "Postcode_full",
        "LSOA21CD",
        "LSOA21NM",
        "voa_sector_for_lfb_group",
        "avg_premises_floor_area_m2",
        "m2_per_person_no_time_factor",
        "affected_population_estimate_no_time_factor",
        "population_estimate_method",
    ]
    fire_est[keep_cols].to_csv(
        OUT_DIR / "fire_nonres_2021_2023_population_estimate_voa_lsoa.csv", index=False
    )
    all_est[keep_cols].to_csv(
        OUT_DIR / "all_nonres_2021_2023_population_estimate_voa_lsoa.csv", index=False
    )
    summary.to_csv(OUT_DIR / "population_estimate_voa_lsoa_summary.csv", index=False)

    print("Saved population estimates")
    print(summary.to_string(index=False))


if __name__ == "__main__":
    main()
