from __future__ import annotations

import json
from datetime import datetime
from pathlib import Path

import pandas as pd


PROJECT_DIR = Path(__file__).resolve().parents[1]
DATA_RAW = PROJECT_DIR / "data_raw"
OUTPUT_DIR = PROJECT_DIR / "outputs" / "population_feasibility"
NOTEBOOK_PATH = PROJECT_DIR / "notebooks" / "03_building_level_population_feasibility.ipynb"

INCIDENT_FILE = DATA_RAW / "LFB Incident data from 2018 - 2023.xlsx"


USECOLS = [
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
    "Postcode_full",
    "Postcode_district",
    "UPRN",
    "USRN",
    "IncGeo_BoroughCode",
    "IncGeo_BoroughName",
    "Easting_m",
    "Northing_m",
    "Easting_rounded",
    "Northing_rounded",
    "Latitude",
    "Longitude",
    "NumCalls",
]


SOURCE_CATALOGUE = [
    {
        "source": "LFB Incident Records 2018-2023",
        "role": "Base incident records: incident time, UPRN, property type and coordinates.",
        "link": "local file: data_raw/LFB Incident data from 2018 - 2023.xlsx",
    },
    {
        "source": "UPRN guidance / OS Open UPRN",
        "role": "UPRN is the address/building identifier used to connect incident records to external property datasets.",
        "link": "https://gdsgeospatial.blog.gov.uk/2026/01/23/unlocking-better-outcomes-the-power-of-uprns-in-linking-data/",
    },
    {
        "source": "Non-domestic EPC register API",
        "role": "Candidate building-level source for UPRN-linked total floor area and building use.",
        "link": "https://epc.opendatacommunities.org/docs/api/non-domestic",
    },
    {
        "source": "VOA non-domestic business floorspace statistics / property attributes",
        "role": "Candidate non-domestic floorspace source for commercial hereditaments where UPRN or address matching is possible.",
        "link": "https://www.gov.uk/government/publications/non-domestic-rating-business-floorspace-quality-assurance-of-administrative-data-and-public-consultation/voa-non-domestic-property-attribute-data-quality-assurance-of-business-floorspace-statistics",
    },
    {
        "source": "Approved Document B Volume 2, Table D1",
        "role": "Official floor-space factors for occupant capacity when actual occupant numbers are not known.",
        "link": "https://assets.publishing.service.gov.uk/media/677fa347d119b345376655ea/Approved_Document_B__fire_safety__volume_2_-_Buildings_other_than_dwellings__2019_edition_incorporating_2020_amendments.pdf",
    },
    {
        "source": "Employment Density Guide",
        "role": "Employment density values for average workplace population in offices, industrial and retail premises.",
        "link": "https://www.gov.uk/government/publications/employment-densities-guide",
    },
    {
        "source": "DfE School Capacity data",
        "role": "School-level pupils-on-roll and places; useful for single-building schools or site-level upper bounds.",
        "link": "https://www.gov.uk/government/statistics/school-capacity-in-england-academic-year-2023-to-2024/",
    },
    {
        "source": "CQC Care Directory",
        "role": "Care home registered bed numbers; useful when healthcare/care premises can be matched by address.",
        "link": "https://www.cqc.org.uk/about-us/transparency/using-cqc-data",
    },
    {
        "source": "NHS ERIC",
        "role": "NHS estate site-level data; useful for hospital site area checks, but not enough by itself for one building.",
        "link": "https://digital.nhs.uk/data-and-information/publications/statistical/estates-returns-information-collection",
    },
    {
        "source": "GlobalBuildingAtlas",
        "role": "Building polygons and height/LoD1 3D data for estimating floor area by spatial join where EPC/VOA floor area is unavailable.",
        "link": "https://github.com/zhu-xlab/GlobalBuildingAtlas",
    },
    {
        "source": "Google Open Buildings",
        "role": "Building footprints; useful conceptually, but not the preferred London source because coverage is not targeted at the UK and height/floors are absent.",
        "link": "https://sites.research.google/gr/open-buildings/",
    },
]


GROUP_STRATEGY = {
    "food_drink": {
        "tier": "Tier 1 - building-floor-area method",
        "population_method": "floor_area_m2 / floor_space_factor_m2_per_person",
        "primary_external_data": "Non-domestic EPC or VOA for floor area; GlobalBuildingAtlas footprint/height if no floor-area record.",
        "people_density_source": "Approved Document B Table D1: restaurant/dining/lounge/bar areas; use 1.0 m2/person as a central no-time-factor capacity proxy, with pub standing areas as an upper-bound sensitivity.",
        "central_m2_per_person": 1.0,
        "confidence": "High if UPRN-linked floor area is found; medium if floor area is estimated from 3D geometry.",
        "caveat": "Customer count is strongly time-dependent; this run intentionally does not apply time factors.",
    },
    "retail": {
        "tier": "Tier 1 - building-floor-area method",
        "population_method": "floor_area_m2 / retail_floor_space_factor_m2_per_person",
        "primary_external_data": "Non-domestic EPC or VOA for floor area; GlobalBuildingAtlas footprint/height if no floor-area record.",
        "people_density_source": "Approved Document B Table D1 shop sales area factors; HCA Employment Density Guide can be used separately for staff-only estimates.",
        "central_m2_per_person": 2.0,
        "confidence": "High for single shop/supermarket with floor-area record; lower for shopping centres unless the alarm unit/zone is known.",
        "caveat": "Shopping centres are multi-unit premises; whole-building floor area may overstate the alarm zone.",
    },
    "office": {
        "tier": "Tier 1 - building-floor-area method",
        "population_method": "floor_area_m2 / office_m2_per_worker",
        "primary_external_data": "Non-domestic EPC or VOA for floor area; GlobalBuildingAtlas footprint/height if no floor-area record.",
        "people_density_source": "Employment Density Guide: general office employment density; Approved Document B office factor can be used as a higher capacity sensitivity.",
        "central_m2_per_person": 12.0,
        "confidence": "High if floor area is UPRN-linked and the building is primarily office.",
        "caveat": "Hybrid work makes this an average working-population proxy, not instantaneous occupancy.",
    },
    "industrial": {
        "tier": "Tier 1 - building-floor-area method",
        "population_method": "floor_area_m2 / industrial_m2_per_worker",
        "primary_external_data": "Non-domestic EPC or VOA for floor area; GlobalBuildingAtlas footprint/height if no floor-area record.",
        "people_density_source": "Employment Density Guide: factory/general industrial and warehouse densities.",
        "central_m2_per_person": None,
        "confidence": "Medium to high, depending on whether the property type is warehouse, factory or processing plant.",
        "caveat": "Warehouses have much lower worker density than factories; density must vary by PropertyType.",
    },
    "education": {
        "tier": "Tier 2 - direct count only when single-building; otherwise area allocation",
        "population_method": "single-building school: pupils_on_roll + staff; multi-building campus: site population * alarm_building_floor_area / total_site_floor_area",
        "primary_external_data": "DfE School Capacity/GIAS for school-level pupils and places; EPC/GBA for alarm-building floor area.",
        "people_density_source": "Capacity/direct count preferred; area-density only as fallback.",
        "central_m2_per_person": None,
        "confidence": "High for small single-building schools; medium or low for university/campus buildings without building-level timetable/capacity.",
        "caveat": "School/university registration is site-level and should not be assigned directly to one building unless the UPRN is a single-building premise.",
    },
    "healthcare": {
        "tier": "Tier 2 - direct count or site allocation",
        "population_method": "care home: beds + staff; hospital: building function and floor area, or site population allocated by building floor-area share",
        "primary_external_data": "CQC Care Directory for care-home beds; NHS ERIC for hospital estate/site context; EPC/GBA for building floor area.",
        "people_density_source": "Direct beds/staff for care buildings; office/clinic/floor-area factors for non-ward buildings.",
        "central_m2_per_person": None,
        "confidence": "High for care homes with beds; medium/low for hospitals unless the alarm building function is known.",
        "caveat": "Hospital site staff/beds/outpatients are not one-building counts.",
    },
    "institutional": {
        "tier": "Tier 2 - direct count or site allocation",
        "population_method": "registered capacity or site population allocated to alarm building by floor-area share",
        "primary_external_data": "Institution-specific capacity data and building floor area from EPC/GBA/planning documents.",
        "people_density_source": "Direct capacity preferred.",
        "central_m2_per_person": None,
        "confidence": "Medium if capacity and building extent are known; low otherwise.",
        "caveat": "Prison/young offender sites are multi-building and secure; public open datasets may be site-level.",
    },
    "ancillary_non_residential": {
        "tier": "Tier 3 - low-occupancy fixed proxy",
        "population_method": "fixed low value, usually 0-2 people; do not use large building population proxy.",
        "primary_external_data": "Incident PropertyType is usually sufficient for a low-occupancy assumption.",
        "people_density_source": "Assumption, not external density; sensitivity test recommended.",
        "central_m2_per_person": None,
        "confidence": "High for treating as low disruption population; low for estimating exact people.",
        "caveat": "Large social disruption is unlikely for private sheds/garages unless attached to a larger occupied premise.",
    },
    "transport_hub": {
        "tier": "Tier 4 - specialist external flow model",
        "population_method": "station/terminal passenger flow by time plus building/zone allocation",
        "primary_external_data": "TfL/National Rail passenger entries/exits, station plans, and alarm zone/building footprint.",
        "people_density_source": "Passenger flow data rather than simple floor-area density.",
        "central_m2_per_person": None,
        "confidence": "Low without station-specific flow and alarm-zone information.",
        "caveat": "A platform/concourse alarm affects transient passengers; floor area alone is a poor average-population proxy.",
    },
    "civic_leisure": {
        "tier": "Tier 4 - mixed venue method",
        "population_method": "venue capacity or floor-area factors by sub-use",
        "primary_external_data": "Venue capacity, EPC/GBA floor area, and Approved Document B floor-space factors.",
        "people_density_source": "Approved Document B Table D1 varies sharply by use, from assembly to library/gym.",
        "central_m2_per_person": None,
        "confidence": "Medium for known venues; low for mixed civic category as a whole.",
        "caveat": "Churches, gyms, libraries and theatres are too different for one category-level density.",
    },
    "emergency_service": {
        "tier": "Tier 4 - simplify",
        "population_method": "fixed station staffing proxy or exclude from main population model",
        "primary_external_data": "Station staffing/shift assumptions if needed.",
        "people_density_source": "Direct staffing assumptions.",
        "central_m2_per_person": None,
        "confidence": "Low importance due to very small count.",
        "caveat": "Small category; not worth a complex external-data linkage in the first-stage model.",
    },
    "other_unknown": {
        "tier": "Tier 5 - exclude from main building-level population estimate",
        "population_method": "descriptive count only, or conservative fallback in sensitivity analysis",
        "primary_external_data": "Requires manual reclassification or richer address/building use data.",
        "people_density_source": "Not defensible as a single mixed category.",
        "central_m2_per_person": None,
        "confidence": "Low.",
        "caveat": "Category is too heterogeneous for a single population method.",
    },
}


def classify_building_group_final(property_type: str) -> tuple[str, str]:
    p = str(property_type).lower().strip()

    if p in [
        "infant/primary school",
        "secondary school",
        "pre school/nursery",
        "college/university",
        "other education establishment",
    ]:
        return "Group A", "education"
    if p in ["hospital", "medical/health centre"]:
        return "Group A", "healthcare"
    if p in ["fire station", "police station"]:
        return "Group A", "emergency_service"
    if p in [
        "library",
        "leisure centre",
        "gym",
        "community centre/hall",
        "church/chapel",
        "theatre",
        "cinema",
        "sports pavilion/shower block/changing facility",
    ]:
        return "Group A", "civic_leisure"
    if p in [
        "train station - platform (below ground)",
        "train station - elsewhere",
        "train station - platform (at ground level or elevated)",
        "airport - terminal",
        "railway building - other",
    ]:
        return "Group A", "transport_hub"
    if p in ["prison", "young offenders unit"]:
        return "Group A", "institutional"

    if p in [
        "purpose built office",
        "converted office",
        "other office/call centre type building",
        "bank/building society",
        "central government office",
        "local government office",
        "ministry of defence office",
        "post office (purpose built)",
        "post office (within other shop/premises)",
        "temporary office (eg portacabin)",
    ]:
        return "Group B", "office"
    if p in [
        "single shop",
        "large supermarket",
        "shopping centre",
        "other retail",
        "hairdresser",
        "laundrette",
    ]:
        return "Group B", "retail"
    if p in [
        "restaurant/cafe",
        "pub/wine bar/bar",
        "takeaway/ fast food",
        "other public building",
        "other public utility works",
        "public toilets",
    ]:
        return "Group B", "food_drink"
    if p in [
        "warehouse",
        "factory",
        "food and drink processing",
        "recycling plant",
        "electricity power station",
        "vehicle repair workshop",
        "other retail warehouse",
        "diy warehouse",
        "electrical warehouse",
        "furniture warehouse",
        "other industrial manufacturing facility",
        "other industrial processing plant",
    ]:
        return "Group B", "industrial"
    if p in [
        "private garden shed",
        "private garage",
        "private summer house",
        "tractor shed",
        "trains - engine shed",
    ]:
        return "Ancillary", "ancillary_non_residential"

    if "school" in p or "college" in p or "university" in p:
        return "Group A", "education"
    if "hospital" in p or "medical" in p or "health" in p:
        return "Group A", "healthcare"
    if "prison" in p or "young offenders" in p:
        return "Group A", "institutional"
    if "office" in p or "bank" in p:
        return "Group B", "office"
    if (
        "shop" in p
        or "supermarket" in p
        or "retail" in p
        or "hairdresser" in p
        or "laundrette" in p
    ):
        return "Group B", "retail"
    if "restaurant" in p or "cafe" in p or "pub" in p or "takeaway" in p:
        return "Group B", "food_drink"
    if (
        "warehouse" in p
        or "factory" in p
        or "industrial" in p
        or "recycling" in p
        or "power station" in p
        or "repair workshop" in p
    ):
        return "Group B", "industrial"
    if "station" in p or "airport" in p or "railway" in p:
        return "Group A", "transport_hub"
    if "shed" in p or "garage" in p or "summer house" in p:
        return "Ancillary", "ancillary_non_residential"

    return "Other", "other_unknown"


def valid_uprn(series: pd.Series) -> pd.Series:
    s = series.astype("string").str.strip().str.replace(r"\.0$", "", regex=True)
    return s.notna() & ~s.isin(["", "0", "nan", "<NA>"])


def industrial_density_m2_per_person(property_type: str) -> float | None:
    p = str(property_type).lower()
    if "warehouse" in p or "storage" in p:
        return 70.0
    if "factory" in p or "processing" in p or "manufacturing" in p or "workshop" in p:
        return 36.0
    return 36.0


def central_density(row: pd.Series) -> float | None:
    group = row["building_group_final"]
    if group == "industrial":
        return industrial_density_m2_per_person(row["PropertyType"])
    value = GROUP_STRATEGY[group]["central_m2_per_person"]
    if value is None:
        return None
    return float(value)


def prepare_base_data() -> tuple[pd.DataFrame, pd.DataFrame]:
    incident_df = pd.read_excel(INCIDENT_FILE, usecols=USECOLS)
    nonres = incident_df[
        incident_df["CalYear"].isin([2021, 2022, 2023])
        & incident_df["PropertyCategory"].astype(str).str.contains("Non", case=False, na=False)
    ].copy()

    nonres["PropertyType_clean"] = nonres["PropertyType"].astype(str).str.strip().str.lower()
    classified = nonres["PropertyType_clean"].apply(classify_building_group_final)
    nonres["main_group_final"] = classified.str[0]
    nonres["building_group_final"] = classified.str[1]
    nonres["valid_uprn"] = valid_uprn(nonres["UPRN"])
    nonres["has_coordinates"] = (
        nonres[["Easting_m", "Northing_m"]].notna().all(axis=1)
        | nonres[["Latitude", "Longitude"]].notna().all(axis=1)
        | nonres[["Easting_rounded", "Northing_rounded"]].notna().all(axis=1)
    )
    nonres["building_identifier_ready"] = nonres["valid_uprn"] & nonres["has_coordinates"]
    nonres["strategy_tier"] = nonres["building_group_final"].map(
        {k: v["tier"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["population_method"] = nonres["building_group_final"].map(
        {k: v["population_method"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["primary_external_data"] = nonres["building_group_final"].map(
        {k: v["primary_external_data"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["people_density_source"] = nonres["building_group_final"].map(
        {k: v["people_density_source"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["confidence"] = nonres["building_group_final"].map(
        {k: v["confidence"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["caveat"] = nonres["building_group_final"].map(
        {k: v["caveat"] for k, v in GROUP_STRATEGY.items()}
    )
    nonres["central_m2_per_person_no_time_factor"] = nonres.apply(central_density, axis=1)
    nonres["people_per_1000sqm_no_time_factor"] = (
        1000 / nonres["central_m2_per_person_no_time_factor"]
    ).round(1)

    fire_nonres = nonres[nonres["IncidentGroup"] == "Fire"].copy()
    return nonres, fire_nonres


def group_summary(df: pd.DataFrame, scope: str) -> pd.DataFrame:
    rows = []
    total = len(df)
    for group, temp in df.groupby("building_group_final", dropna=False):
        valid = temp["valid_uprn"].sum()
        ready = temp["building_identifier_ready"].sum()
        strategy = GROUP_STRATEGY[group]
        unique_uprn = temp.loc[temp["valid_uprn"], "UPRN"].astype(str).nunique()
        rows.append(
            {
                "scope": scope,
                "building_group_final": group,
                "incident_count": len(temp),
                "incident_pct": round(len(temp) / total * 100, 2) if total else 0,
                "valid_uprn_count": int(valid),
                "valid_uprn_pct": round(valid / len(temp) * 100, 2) if len(temp) else 0,
                "building_identifier_ready_count": int(ready),
                "building_identifier_ready_pct": round(ready / len(temp) * 100, 2)
                if len(temp)
                else 0,
                "unique_valid_uprn": unique_uprn,
                "strategy_tier": strategy["tier"],
                "population_method": strategy["population_method"],
                "primary_external_data": strategy["primary_external_data"],
                "people_density_source": strategy["people_density_source"],
                "central_m2_per_person_no_time_factor": strategy["central_m2_per_person"],
                "people_per_1000sqm_no_time_factor": (
                    round(1000 / strategy["central_m2_per_person"], 1)
                    if strategy["central_m2_per_person"]
                    else None
                ),
                "confidence": strategy["confidence"],
                "caveat": strategy["caveat"],
            }
        )
    return pd.DataFrame(rows).sort_values("incident_count", ascending=False)


def scope_summary(df: pd.DataFrame, scope: str) -> dict:
    return {
        "scope": scope,
        "incident_count": len(df),
        "unique_valid_uprn": df.loc[df["valid_uprn"], "UPRN"].astype(str).nunique(),
        "valid_uprn_count": int(df["valid_uprn"].sum()),
        "valid_uprn_pct": round(df["valid_uprn"].mean() * 100, 2),
        "has_coordinates_count": int(df["has_coordinates"].sum()),
        "has_coordinates_pct": round(df["has_coordinates"].mean() * 100, 2),
        "building_identifier_ready_count": int(df["building_identifier_ready"].sum()),
        "building_identifier_ready_pct": round(df["building_identifier_ready"].mean() * 100, 2),
        "tier1_floor_area_method_count": int(
            df["building_group_final"].isin(["food_drink", "retail", "office", "industrial"]).sum()
        ),
        "tier1_floor_area_method_pct": round(
            df["building_group_final"].isin(["food_drink", "retail", "office", "industrial"]).mean()
            * 100,
            2,
        ),
    }


def property_type_summary(df: pd.DataFrame, scope: str) -> pd.DataFrame:
    out = (
        df.groupby(["PropertyType", "main_group_final", "building_group_final"], dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            valid_uprn_count=("valid_uprn", "sum"),
            building_identifier_ready_count=("building_identifier_ready", "sum"),
            unique_valid_uprn=("UPRN", lambda x: x[df.loc[x.index, "valid_uprn"]].astype(str).nunique()),
        )
        .reset_index()
    )
    out["scope"] = scope
    out["incident_pct"] = (out["incident_count"] / len(df) * 100).round(2)
    out["valid_uprn_pct"] = (out["valid_uprn_count"] / out["incident_count"] * 100).round(2)
    return out.sort_values("incident_count", ascending=False)


def recurrent_buildings(df: pd.DataFrame, scope: str) -> pd.DataFrame:
    valid = df[df["valid_uprn"]].copy()
    out = (
        valid.groupby(["UPRN"], dropna=False)
        .agg(
            incident_count=("IncidentNumber", "size"),
            first_year=("CalYear", "min"),
            last_year=("CalYear", "max"),
            property_types=("PropertyType", lambda x: "; ".join(sorted(set(map(str, x)))[:5])),
            building_groups=("building_group_final", lambda x: "; ".join(sorted(set(map(str, x)))[:5])),
            postcode_full=("Postcode_full", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            borough=("IncGeo_BoroughName", lambda x: x.dropna().astype(str).mode().iloc[0] if not x.dropna().empty else ""),
            latitude=("Latitude", "median"),
            longitude=("Longitude", "median"),
        )
        .reset_index()
    )
    out["scope"] = scope
    return out.sort_values("incident_count", ascending=False)


def write_notebook(
    nonres_summary: pd.DataFrame,
    fire_summary: pd.DataFrame,
    scope_summary_df: pd.DataFrame,
    fire_property_top: pd.DataFrame,
    top_recurrent_fire: pd.DataFrame,
) -> None:
    def md(text: str) -> dict:
        return {"cell_type": "markdown", "metadata": {}, "source": text.splitlines(True)}

    def code(src: str, output_text: str = "") -> dict:
        cell = {
            "cell_type": "code",
            "execution_count": None,
            "metadata": {},
            "outputs": [],
            "source": src.splitlines(True),
        }
        if output_text:
            cell["outputs"].append(
                {
                    "name": "stdout",
                    "output_type": "stream",
                    "text": output_text.splitlines(True),
                }
            )
        return cell

    cells = [
        md(
            "# Building-level population feasibility for non-dwelling incidents, 2021-2023\n\n"
            "This notebook tests whether London Fire Brigade incident records can support a building-level affected-population estimate for non-dwelling social disruption. "
            "The test deliberately does **not** multiply by time-of-day occupancy factors. The aim is to verify whether each incident can be tied to a building identifier and whether the building type has a defensible external population data route.\n"
        ),
        md(
            "## Method logic\n\n"
            "1. Read `LFB Incident data from 2018 - 2023.xlsx`.\n"
            "2. Restrict to `CalYear` 2021-2023 and `PropertyCategory == Non Residential`.\n"
            "3. Create two scopes: all non-residential incidents, and fire-only non-residential incidents.\n"
            "4. Reapply the final non-dwelling property-type classification used in the previous notebooks.\n"
            "5. For each record, test whether `UPRN` is valid and whether coordinates are present. A record is considered building-linkage-ready when both are available.\n"
            "6. Assign a population estimation strategy by building group: floor-area density, direct capacity/site allocation, low-occupancy fixed proxy, specialist flow model, or exclusion/fallback.\n"
        ),
        code(
            "from pathlib import Path\n"
            "import pandas as pd\n\n"
            "project_dir = Path(r'F:/dissertation_fire_disruption')\n"
            "out_dir = project_dir / 'outputs' / 'population_feasibility'\n"
            "scope_summary = pd.read_csv(out_dir / 'scope_summary.csv')\n"
            "fire_by_group = pd.read_csv(out_dir / 'fire_nonres_2021_2023_by_group.csv')\n"
            "all_by_group = pd.read_csv(out_dir / 'all_nonres_2021_2023_by_group.csv')\n"
            "fire_property_top = pd.read_csv(out_dir / 'fire_nonres_2021_2023_by_propertytype.csv').head(20)\n"
            "top_recurrent_fire = pd.read_csv(out_dir / 'fire_nonres_2021_2023_recurrent_buildings.csv').head(20)\n"
            "scope_summary",
            scope_summary_df.to_string(index=False),
        ),
        md(
            "## Scope summary\n\n"
            "The key feasibility test is strong: most 2021-2023 non-dwelling records contain a valid UPRN and coordinates, so the incident records can be used to attempt building-level linkage. "
            "The remaining limitation is not the LFB data, but access to building-level floor area or direct capacity data from external sources."
        ),
        code("fire_by_group", fire_summary.to_string(index=False)),
        md(
            "## Fire non-dwelling result by building group\n\n"
            "The fire-only scope is closer to the classification table already used in the dissertation workflow. "
            "For social disruption population, the strongest first-stage candidates are `food_drink`, `retail`, `office`, and `industrial`, because each can use the same basic formula once a UPRN-linked floor area is obtained:\n\n"
            "`affected_people_no_time_factor = building_floor_area_m2 / m2_per_person`\n\n"
            "For `education`, `healthcare`, and `institutional`, the UPRN helps identify the alarm building, but site registration totals should not be assigned directly to that building unless it is a single-building premise."
        ),
        code("fire_property_top", fire_property_top.to_string(index=False)),
        md(
            "## Top property types\n\n"
            "The property-type distribution confirms that the first external-data work should focus on common, formula-friendly categories: private ancillary buildings, restaurants/pubs/takeaways, retail premises, warehouses/factories, and offices. "
            "Hospitals, schools and universities are important for case studies, but not the highest-volume group in the 2021-2023 fire-only scope."
        ),
        code("top_recurrent_fire", top_recurrent_fire.to_string(index=False)),
        md(
            "## Recurrent UPRN candidates\n\n"
            "Repeated UPRNs are useful case-study candidates because one external lookup can support multiple incidents. "
            "The table above intentionally uses UPRN, postcode, property type and borough rather than assuming a building name from the incident file."
        ),
        md(
            "## External data interpretation\n\n"
            "- Non-domestic EPC and VOA floorspace data are the most direct way to turn UPRN into floor area for offices, shops, restaurants and industrial premises.\n"
            "- GlobalBuildingAtlas is useful where EPC/VOA floor area is missing: spatially join the UPRN coordinate to a building polygon, estimate floors from height, then calculate `footprint_area * floors`.\n"
            "- Approved Document B Table D1 provides capacity-style floor-space factors when actual occupants are unknown. This is especially useful for public-facing premises such as restaurants, bars and shops.\n"
            "- The Employment Density Guide is better for average employee population in offices and industrial premises.\n"
            "- DfE, CQC and NHS ERIC are not automatic building-level counts. They become building-level only when the UPRN is a single-building premise, or when site population can be allocated using alarm-building floor-area share.\n"
        ),
        md(
            "## Bottom line\n\n"
            "The incident records are operationally suitable for building-level linkage because UPRN and coordinates are usually present. "
            "The categories most ready for population estimation are `food_drink`, `retail`, `office`, and `industrial`, provided a floor-area source is added. "
            "`education`, `healthcare`, and `institutional` should be handled as selected case studies or site-allocation models rather than simple registration-count models."
        ),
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
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)

    nonres, fire_nonres = prepare_base_data()

    scope_summary_df = pd.DataFrame(
        [
            scope_summary(nonres, "all_nonres_2021_2023"),
            scope_summary(fire_nonres, "fire_nonres_2021_2023"),
        ]
    )

    all_by_group = group_summary(nonres, "all_nonres_2021_2023")
    fire_by_group = group_summary(fire_nonres, "fire_nonres_2021_2023")

    all_property = property_type_summary(nonres, "all_nonres_2021_2023")
    fire_property = property_type_summary(fire_nonres, "fire_nonres_2021_2023")

    all_recurrent = recurrent_buildings(nonres, "all_nonres_2021_2023")
    fire_recurrent = recurrent_buildings(fire_nonres, "fire_nonres_2021_2023")

    source_catalogue = pd.DataFrame(SOURCE_CATALOGUE)
    strategy_df = pd.DataFrame(
        [{"building_group_final": k, **v} for k, v in GROUP_STRATEGY.items()]
    )

    density_lookup = fire_nonres[
        [
            "IncidentNumber",
            "PropertyType",
            "main_group_final",
            "building_group_final",
            "central_m2_per_person_no_time_factor",
            "people_per_1000sqm_no_time_factor",
            "people_density_source",
        ]
    ].drop_duplicates()

    nonres.to_csv(OUTPUT_DIR / "all_nonres_2021_2023_feasibility_records.csv", index=False)
    fire_nonres.to_csv(OUTPUT_DIR / "fire_nonres_2021_2023_feasibility_records.csv", index=False)
    scope_summary_df.to_csv(OUTPUT_DIR / "scope_summary.csv", index=False)
    all_by_group.to_csv(OUTPUT_DIR / "all_nonres_2021_2023_by_group.csv", index=False)
    fire_by_group.to_csv(OUTPUT_DIR / "fire_nonres_2021_2023_by_group.csv", index=False)
    all_property.to_csv(OUTPUT_DIR / "all_nonres_2021_2023_by_propertytype.csv", index=False)
    fire_property.to_csv(OUTPUT_DIR / "fire_nonres_2021_2023_by_propertytype.csv", index=False)
    all_recurrent.to_csv(OUTPUT_DIR / "all_nonres_2021_2023_recurrent_buildings.csv", index=False)
    fire_recurrent.to_csv(OUTPUT_DIR / "fire_nonres_2021_2023_recurrent_buildings.csv", index=False)
    source_catalogue.to_csv(OUTPUT_DIR / "external_source_catalogue.csv", index=False)
    strategy_df.to_csv(OUTPUT_DIR / "population_strategy_by_group.csv", index=False)
    density_lookup.to_csv(OUTPUT_DIR / "fire_nonres_density_lookup_by_propertytype.csv", index=False)

    write_notebook(
        nonres_summary=all_by_group,
        fire_summary=fire_by_group,
        scope_summary_df=scope_summary_df,
        fire_property_top=fire_property.head(20),
        top_recurrent_fire=fire_recurrent.head(20),
    )

    run_summary = {
        "created_at": datetime.now().isoformat(timespec="seconds"),
        "incident_file": str(INCIDENT_FILE),
        "notebook": str(NOTEBOOK_PATH),
        "output_dir": str(OUTPUT_DIR),
        "outputs": sorted(p.name for p in OUTPUT_DIR.glob("*.csv")),
    }
    (OUTPUT_DIR / "run_summary.json").write_text(json.dumps(run_summary, indent=2), encoding="utf-8")

    print(json.dumps(run_summary, indent=2))
    print("\nScope summary:")
    print(scope_summary_df.to_string(index=False))
    print("\nFire non-residential by group:")
    print(fire_by_group[[
        "building_group_final",
        "incident_count",
        "incident_pct",
        "valid_uprn_pct",
        "building_identifier_ready_pct",
        "unique_valid_uprn",
        "strategy_tier",
    ]].to_string(index=False))


if __name__ == "__main__":
    main()
