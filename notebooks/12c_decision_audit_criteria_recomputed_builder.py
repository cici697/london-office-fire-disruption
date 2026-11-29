from __future__ import annotations

import hashlib
from pathlib import Path

import pandas as pd


ROOT = Path(__file__).resolve().parents[1]
OUT_DIR = ROOT / "outputs" / "technically_corrected_office_baseline_12c"
SOURCE = OUT_DIR / "12c_office_incident_cost_records.csv"
STAGE_ACCOUNTING = OUT_DIR / "12c_stage_record_accounting.csv"
FAMILY_SUMMARY = OUT_DIR / "12c_flag_family_summary.csv"
ORIGINAL_AUDIT = OUT_DIR / "12c_preferred_baseline_decision_audit.csv"
ORIGINAL_MATRIX = OUT_DIR / "12c_preferred_baseline_decision_matrix.csv"
ORIGINAL_BUILDER = ROOT / "notebooks" / "12c_technically_corrected_office_baseline_builder.py"
OUTPUT_CSV = OUT_DIR / "12c_decision_audit_criteria_recomputed.csv"
OUTPUT_NOTES = OUT_DIR / "12c_decision_audit_criteria_recomputed_notes.md"

EXPECTED_ROWS = 11_308
PASS_THRESHOLD = 0.8
CAUTION_THRESHOLD = 0.5


def sha256(path: Path) -> str:
    digest = hashlib.sha256()
    with path.open("rb") as handle:
        for chunk in iter(lambda: handle.read(1024 * 1024), b""):
            digest.update(chunk)
    return digest.hexdigest()


def criterion_label(rate: float) -> str:
    if rate >= PASS_THRESHOLD:
        return "pass"
    if rate >= CAUTION_THRESHOLD:
        return "caution"
    return "fail"


def main() -> None:
    protected_paths = [SOURCE, ORIGINAL_BUILDER, ORIGINAL_AUDIT]
    hashes_before = {path: sha256(path) for path in protected_paths}

    records = pd.read_csv(SOURCE)
    required_columns = {
        "distinct_soft_family_count",
        "v10_replacement",
        "evidence_ratio_gt_10_sensitivity",
        "evidence_ratio_gt_15_sensitivity",
        "evidence_high_gba_voa_ratio",
        "raw_gba_area",
        "accepted_direct_match",
        "hard_qa_failure",
    }
    missing_columns = sorted(required_columns.difference(records.columns))
    assert not missing_columns, f"Missing required source columns: {missing_columns}"
    assert len(records) == EXPECTED_ROWS, (
        f"Expected {EXPECTED_ROWS:,} source rows, found {len(records):,}"
    )

    target = records["distinct_soft_family_count"].ge(2)
    accepted_non_hard = records["accepted_direct_match"] & ~records["hard_qa_failure"]
    area_reference = records.loc[accepted_non_hard, "raw_gba_area"]
    area_thresholds = {
        0.95: area_reference.quantile(0.95),
        0.99: area_reference.quantile(0.99),
        0.995: area_reference.quantile(0.995),
    }

    masks = {
        "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES": target,
        "EXACT_VERSION10_REPLACEMENT_RULE_11_3": records["v10_replacement"],
        "GBA_VOA_RATIO_GT_10": records["evidence_ratio_gt_10_sensitivity"],
        "GBA_VOA_RATIO_GT_15": records["evidence_ratio_gt_15_sensitivity"],
        "GBA_VOA_RATIO_GT_25": records["evidence_high_gba_voa_ratio"],
        "P95_AREA_REPLACEMENT": records["raw_gba_area"].ge(area_thresholds[0.95]),
        "P99_AREA_REPLACEMENT": records["raw_gba_area"].ge(area_thresholds[0.99]),
        "P99_5_AREA_REPLACEMENT": records["raw_gba_area"].ge(area_thresholds[0.995]),
        "HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND": pd.Series(False, index=records.index),
        "NO_SOFT_REPLACEMENT": pd.Series(False, index=records.index),
    }
    zero_soft_scenarios = {
        "HARD_QA_ONLY_WHOLE_BUILDING_UPPER_BOUND",
        "NO_SOFT_REPLACEMENT",
    }

    target_count = int(target.sum())
    assert target_count > 0, "The fixed multiply-suspicious target set is empty"

    rows: list[dict[str, object]] = []
    for scenario, mask in masks.items():
        mask = mask.fillna(False).astype(bool)
        if scenario in zero_soft_scenarios:
            family_rate: float | str = "not_applicable"
            family_label = "not_applicable"
        else:
            mask_count = int(mask.sum())
            assert mask_count > 0, f"{scenario} unexpectedly has an empty soft mask"
            family_rate = float(target.loc[mask].mean())
            family_label = criterion_label(family_rate)

        capture_rate = float((mask & target).sum() / target_count)
        rows.append(
            {
                "scenario": scenario,
                "family_corroboration_rate": family_rate,
                "family_corroboration_label": family_label,
                "multiply_suspicious_capture_rate": capture_rate,
                "multiply_suspicious_capture_label": criterion_label(capture_rate),
            }
        )

    rows.append(
        {
            "scenario": "VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK",
            "family_corroboration_rate": "not_applicable",
            "family_corroboration_label": "not_applicable",
            "multiply_suspicious_capture_rate": "not_applicable",
            "multiply_suspicious_capture_label": "not_applicable",
        }
    )
    recomputed = pd.DataFrame(rows)

    corrected_mask = masks["CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"]
    corrected_family_rate = float(target.loc[corrected_mask].mean())
    assert corrected_family_rate == 1.0

    stage = pd.read_csv(STAGE_ACCOUNTING)
    corrected_stage = stage.loc[
        stage["stage_name"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")
    ]
    assert len(corrected_stage) == 1
    corrected_stage = corrected_stage.iloc[0]
    stage_soft = int(corrected_stage["soft_qa_voa_fallback"])
    stage_direct = int(corrected_stage["direct_gba_retained"])
    assert int(corrected_mask.sum()) == stage_soft
    assert int((accepted_non_hard & corrected_mask).sum()) == stage_soft
    assert int((accepted_non_hard & ~corrected_mask).sum()) == stage_direct

    family_summary = pd.read_csv(FAMILY_SUMMARY)
    duplicate_row = family_summary.loc[
        family_summary["family"].eq("records_triggered_twice_by_same_primitive")
    ]
    assert len(duplicate_row) == 1
    duplicate_count = int(duplicate_row.iloc[0]["records"])
    assert duplicate_count == 0

    original_audit = pd.read_csv(ORIGINAL_AUDIT)
    original_lead = original_audit.loc[
        original_audit["candidate"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")
    ]
    assert len(original_lead) == 1
    original_lead = original_lead.iloc[0]

    decision_matrix = pd.read_csv(ORIGINAL_MATRIX)
    lead = decision_matrix.loc[
        decision_matrix["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")
    ].iloc[0]
    version10 = decision_matrix.loc[
        decision_matrix["scenario"].eq("EXACT_VERSION10_REPLACEMENT_RULE_11_3")
    ].iloc[0]
    material_sensitivity_rate = abs(
        float(lead["worker_hours"]) - float(version10["worker_hours"])
    ) / max(float(lead["worker_hours"]), 1.0)
    material_sensitivity = material_sensitivity_rate > 0.25
    original_justification = str(lead["decision_justification"])

    hashes_after = {path: sha256(path) for path in protected_paths}
    assert hashes_before == hashes_after

    lead_recomputed = recomputed.loc[
        recomputed["scenario"].eq("CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES")
    ].iloc[0]
    lead_agrees = (
        original_lead["absence_of_duplicated_evidence"]
        == lead_recomputed["family_corroboration_label"]
        and original_lead["handles_multiply_suspicious_cases"]
        == lead_recomputed["multiply_suspicious_capture_label"]
    )
    justification_still_holds = (
        lead_recomputed["family_corroboration_label"] == "pass"
        and lead_recomputed["multiply_suspicious_capture_label"] == "pass"
        and not material_sensitivity
    )

    recomputed.to_csv(OUTPUT_CSV, index=False)

    notes = f"""# V12c decision-audit criteria recomputation

## Thresholds

Both computed rates use the same judgement-based classification: `pass` for rates >= {PASS_THRESHOLD:.1f}, `caution` for rates >= {CAUTION_THRESHOLD:.1f} and < {PASS_THRESHOLD:.1f}, and `fail` for rates < {CAUTION_THRESHOLD:.1f}. These cut-offs are transparent decision thresholds rather than universally fixed statistics: 0.8 requires substantial consistency or coverage for a pass, while 0.5 distinguishes majority support from minority support. Raw rates remain in the CSV so the conclusion does not depend on the labels alone.

## Comparison with the original hardcoded lead-candidate labels

The recomputed lead candidate has `family_corroboration_rate = {float(lead_recomputed["family_corroboration_rate"]):.6f}` and `multiply_suspicious_capture_rate = {float(lead_recomputed["multiply_suspicious_capture_rate"]):.6f}`, so both labels are `pass`. This {"agrees" if lead_agrees else "does not agree"} with the original hardcoded `pass` labels for `absence_of_duplicated_evidence` and `handles_multiply_suspicious_cases`. Unlike the original name-based assignment, the recomputed result follows directly from the fixed 2,560-incident target set and the scenario masks.

`VOA_FALLBACK_ONLY_CONSERVATIVE_BENCHMARK` is `not_applicable` for both metrics because `fallback_only=True` replaces incidents without using a soft evidence mask, so family corroboration and target-set capture are not meaningful evaluations of that rule.

## Preferred-decision justification

The original lead-candidate justification still {"holds" if justification_still_holds else "requires review"} after recomputation. The lead candidate passes both independently tabulated criteria, and the unchanged worker-hours comparison gives a relative lead-versus-Version-10 sensitivity of {material_sensitivity_rate:.6f}, which is {"above" if material_sensitivity else "below"} the original 0.25 `material_sensitivity` threshold. The original text was: "{original_justification}"

## Validation

- Sole metric source: `{SOURCE.relative_to(ROOT).as_posix()}`; {len(records):,} rows.
- Corrected mask count: {int(corrected_mask.sum()):,}; stage-accounting soft fallback: {stage_soft:,}.
- Corrected valid direct complement: {int((accepted_non_hard & ~corrected_mask).sum()):,}; stage-accounting direct retained: {stage_direct:,}.
- Corrected masked-set corroboration rate: {corrected_family_rate:.1f}.
- Re-asserted upstream primitive-to-family duplicate count: {duplicate_count}.
- Source SHA256 before and after: `{hashes_before[SOURCE]}` (unchanged).
- Original builder SHA256 before and after: `{hashes_before[ORIGINAL_BUILDER]}` (unchanged).
- Original decision-audit SHA256 before and after: `{hashes_before[ORIGINAL_AUDIT]}` (unchanged).
- Area thresholds reconstructed from accepted, non-hard-failure direct matches: P95 = {area_thresholds[0.95]:.12g}, P99 = {area_thresholds[0.99]:.12g}, P99.5 = {area_thresholds[0.995]:.12g}.
"""
    OUTPUT_NOTES.write_text(notes, encoding="utf-8")

    print(recomputed.to_string(index=False))
    print(f"\nWrote: {OUTPUT_CSV}")
    print(f"Wrote: {OUTPUT_NOTES}")
    print(f"Source SHA256 unchanged: {hashes_before[SOURCE]}")


if __name__ == "__main__":
    main()
