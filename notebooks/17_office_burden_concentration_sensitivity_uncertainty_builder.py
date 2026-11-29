from __future__ import annotations

import argparse
import hashlib
import json
import math
import platform
import shutil
import sys
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
LOCAL_DEPS = ROOT / "_codex_pydeps_spatial"
if LOCAL_DEPS.exists():
    sys.path.insert(0, str(LOCAL_DEPS))

import numpy as np
import pandas as pd

OUT = ROOT / "outputs" / "Analysis17"
DATA_OUT = OUT / "data"
AUDIT_OUT = OUT / "audit"
NOTEBOOK_OUT = OUT / "notebook"
SOURCE_NOTEBOOK = ROOT / "notebooks" / "17_office_burden_concentration_sensitivity_uncertainty.ipynb"
BUILDER_PATH = Path(__file__).resolve()

OFFICE_RECORDS = (
    ROOT
    / "outputs"
    / "technically_corrected_office_baseline_12c"
    / "12c_office_incident_cost_records.csv"
)
SCENARIO_COMPARISON = (
    ROOT
    / "outputs"
    / "technically_corrected_office_baseline_12c"
    / "12c_candidate_concentration_comparison.csv"
)

SCENARIO = "CORRECTED_TWO_DISTINCT_EVIDENCE_FAMILIES"
EXPECTED_N = 10_732
EXPECTED_GINI = 0.7215345306437893
EXPECTED_TOP1 = 28.962154231972836
EXPECTED_TOP5 = 48.7117124135184
N_BOOTSTRAP = 10_000
RANDOM_SEED = 12_345
BOOTSTRAP_BATCH_SIZE = 64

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
    x = pd.to_numeric(pd.Series(values), errors="coerce").dropna().to_numpy(dtype=float)
    x = x[x >= 0]
    if len(x) == 0 or x.sum() == 0:
        return 0.0
    x = np.sort(x)
    n = len(x)
    return float((n + 1 - 2 * np.cumsum(x).sum() / x.sum()) / n)


def top_share(values: pd.Series | np.ndarray, pct: float) -> float:
    x = pd.to_numeric(pd.Series(values), errors="coerce").fillna(0).to_numpy(dtype=float)
    if x.sum() <= 0:
        return 0.0
    x = np.sort(x)
    n_top = max(1, math.ceil(len(x) * pct))
    return float(x[-n_top:].sum() / x.sum() * 100)


def coefficient_of_variation(values: pd.Series) -> float:
    x = pd.to_numeric(values, errors="coerce").dropna()
    return float(x.std(ddof=1) / x.mean())


def protected_hashes() -> dict[str, str]:
    return {
        str(path.relative_to(ROOT)): sha256(path)
        for path in [OFFICE_RECORDS, SCENARIO_COMPARISON]
    }


def initialise() -> dict:
    for path in [OFFICE_RECORDS, SCENARIO_COMPARISON]:
        if not path.exists():
            raise FileNotFoundError(f"Required Analysis 17 input missing: {path}")
    if OUT.exists():
        shutil.rmtree(OUT)
    for path in [DATA_OUT, AUDIT_OUT, NOTEBOOK_OUT]:
        path.mkdir(parents=True, exist_ok=True)
    STATE.clear()
    STATE["started_at"] = time.time()
    STATE["protected_before"] = protected_hashes()
    return {
        "output_directory": str(OUT.relative_to(ROOT)),
        "sole_computational_entry_point": str(OFFICE_RECORDS.relative_to(ROOT)),
        "scenario_pull_through_source": str(SCENARIO_COMPARISON.relative_to(ROOT)),
        "upstream_recomputation": False,
    }


def load_base() -> dict:
    columns = [
        "scenario",
        "valid_population_and_time",
        "workers",
        "disruption_hours",
        "worker_hours",
    ]
    source = pd.read_csv(OFFICE_RECORDS, usecols=columns, low_memory=False)
    valid = parse_bool(source["valid_population_and_time"])
    base = source.loc[source["scenario"].eq(SCENARIO) & valid].copy()
    if len(source) != 11_308:
        raise AssertionError(f"Unexpected source row count: {len(source)} rather than 11,308.")
    if source["scenario"].nunique(dropna=False) != 1 or source["scenario"].iloc[0] != SCENARIO:
        raise AssertionError("The source file does not contain exactly the expected selected scenario label.")
    if len(base) != EXPECTED_N:
        raise AssertionError(f"Filtered base has {len(base)} rows rather than {EXPECTED_N}.")
    for column in ["workers", "disruption_hours", "worker_hours"]:
        base[column] = pd.to_numeric(base[column], errors="coerce")
    if base[["workers", "disruption_hours", "worker_hours"]].isna().any().any():
        raise AssertionError("The filtered base contains missing channel values.")
    max_product_difference = float(
        np.max(np.abs(base["workers"] * base["disruption_hours"] - base["worker_hours"]))
    )
    STATE["source"] = source
    STATE["base"] = base
    STATE["max_product_difference"] = max_product_difference
    return {
        "source_rows": len(source),
        "filtered_base_rows": len(base),
        "max_abs_workers_times_duration_difference": max_product_difference,
    }


def decompose_channels() -> dict:
    base = STATE["base"]
    rows = []
    for channel in ["worker_hours", "workers", "disruption_hours"]:
        rows.append(
            {
                "channel": channel,
                "gini": gini(base[channel]),
                "top_1pct_contribution": top_share(base[channel], 0.01),
                "top_5pct_contribution": top_share(base[channel], 0.05),
                "coefficient_of_variation": coefficient_of_variation(base[channel]),
            }
        )
    decomposition = pd.DataFrame(rows)
    joint_gini = float(
        decomposition.loc[decomposition["channel"].eq("worker_hours"), "gini"].iloc[0]
    )
    if round(joint_gini, 6) != round(EXPECTED_GINI, 6):
        raise AssertionError(
            f"Joint Gini discrepancy: recomputed={joint_gini}, expected={EXPECTED_GINI}. Analysis stopped."
        )
    workers_rank = base["workers"].rank(method="average")
    duration_rank = base["disruption_hours"].rank(method="average")
    spearman = float(workers_rank.corr(duration_rank))
    spearman_df = pd.DataFrame(
        [
            {
                "variable_1": "workers",
                "variable_2": "disruption_hours",
                "spearman_rank_correlation": spearman,
                "n_incidents": len(base),
                "interpretation_boundary": "Descriptive rank association only; not a causal decomposition",
            }
        ]
    )
    write_csv(DATA_OUT / "17_01_population_duration_gini_decomposition.csv", decomposition)
    write_csv(DATA_OUT / "17_01b_population_duration_spearman.csv", spearman_df)
    STATE["decomposition"] = decomposition
    STATE["spearman"] = spearman
    return {
        "joint_gini": joint_gini,
        "population_gini": float(
            decomposition.loc[decomposition["channel"].eq("workers"), "gini"].iloc[0]
        ),
        "duration_gini": float(
            decomposition.loc[decomposition["channel"].eq("disruption_hours"), "gini"].iloc[0]
        ),
        "workers_duration_spearman": spearman,
    }


def bootstrap_headline() -> dict:
    values = STATE["base"]["worker_hours"].to_numpy(dtype=float)
    n = len(values)
    n_top1 = max(1, math.ceil(n * 0.01))
    n_top5 = max(1, math.ceil(n * 0.05))
    rng = np.random.default_rng(RANDOM_SEED)
    gini_draws = np.empty(N_BOOTSTRAP, dtype=float)
    top1_draws = np.empty(N_BOOTSTRAP, dtype=float)
    top5_draws = np.empty(N_BOOTSTRAP, dtype=float)
    completed = 0
    while completed < N_BOOTSTRAP:
        batch_n = min(BOOTSTRAP_BATCH_SIZE, N_BOOTSTRAP - completed)
        indices = rng.integers(0, n, size=(batch_n, n), dtype=np.int32)
        samples = values[indices]
        samples.sort(axis=1)
        totals = samples.sum(axis=1)
        cumulative_sum_totals = np.cumsum(samples, axis=1).sum(axis=1)
        gini_draws[completed : completed + batch_n] = (
            n + 1 - 2 * cumulative_sum_totals / totals
        ) / n
        top1_draws[completed : completed + batch_n] = (
            samples[:, -n_top1:].sum(axis=1) / totals * 100
        )
        top5_draws[completed : completed + batch_n] = (
            samples[:, -n_top5:].sum(axis=1) / totals * 100
        )
        completed += batch_n

    point_estimates = {
        "gini": gini(values),
        "top_1pct_contribution": top_share(values, 0.01),
        "top_5pct_contribution": top_share(values, 0.05),
    }
    draw_sets = {
        "gini": gini_draws,
        "top_1pct_contribution": top1_draws,
        "top_5pct_contribution": top5_draws,
    }
    rows = []
    for metric in ["gini", "top_1pct_contribution", "top_5pct_contribution"]:
        draws = draw_sets[metric]
        rows.append(
            {
                "metric": metric,
                "point_estimate": point_estimates[metric],
                "bootstrap_mean": float(draws.mean()),
                "bootstrap_se": float(draws.std(ddof=1)),
                "ci_lower_95": float(np.quantile(draws, 0.025)),
                "ci_upper_95": float(np.quantile(draws, 0.975)),
                "n_bootstrap": N_BOOTSTRAP,
                "random_seed": RANDOM_SEED,
            }
        )
    bootstrap = pd.DataFrame(rows)
    write_csv(DATA_OUT / "17_02_bootstrap_gini_ci.csv", bootstrap)
    STATE["bootstrap"] = bootstrap
    return {
        "n_bootstrap": N_BOOTSTRAP,
        "random_seed": RANDOM_SEED,
        "gini_ci_95": bootstrap.loc[
            bootstrap["metric"].eq("gini"), ["ci_lower_95", "ci_upper_95"]
        ].iloc[0].to_dict(),
    }


def pull_through_scenarios() -> dict:
    source = pd.read_csv(SCENARIO_COMPARISON)
    expected_columns = {
        "scenario",
        "gini_coefficient",
        "top_1pct_contribution",
        "top_5pct_contribution",
    }
    if not expected_columns.issubset(source.columns):
        raise AssertionError(f"Scenario source schema mismatch: {source.columns.tolist()}")
    if len(source) != 11:
        raise AssertionError(f"Expected 11 existing scenario rows, found {len(source)}.")
    scenarios = source.rename(columns={"gini_coefficient": "gini"})[
        ["scenario", "gini", "top_1pct_contribution", "top_5pct_contribution"]
    ].copy()
    scenarios["uncertainty_type"] = "specification_uncertainty_existing_12c"
    summaries = []
    for label, function in [("min_across_scenarios", "min"), ("max_across_scenarios", "max")]:
        summaries.append(
            {
                "scenario": label,
                "gini": float(getattr(scenarios["gini"], function)()),
                "top_1pct_contribution": float(
                    getattr(scenarios["top_1pct_contribution"], function)()
                ),
                "top_5pct_contribution": float(
                    getattr(scenarios["top_5pct_contribution"], function)()
                ),
                "uncertainty_type": "specification_uncertainty_summary",
            }
        )
    scenario_summary = pd.concat([scenarios, pd.DataFrame(summaries)], ignore_index=True)
    write_csv(DATA_OUT / "17_03_scenario_range_summary.csv", scenario_summary)
    STATE["scenario_source"] = source
    STATE["scenario_summary"] = scenario_summary
    return {
        "existing_scenario_rows": len(source),
        "output_rows_including_min_max": len(scenario_summary),
        "gini_min": float(scenarios["gini"].min()),
        "gini_max": float(scenarios["gini"].max()),
    }


def validate() -> dict:
    base = STATE["base"]
    decomposition = STATE["decomposition"]
    bootstrap = STATE["bootstrap"]
    assertions: list[dict[str, object]] = []

    def check(name: str, passed: bool, observed: object, expected: object = ""):
        assertions.append(
            {
                "assertion": name,
                "passed": bool(passed),
                "observed": str(observed),
                "expected": str(expected),
            }
        )

    joint = decomposition.loc[decomposition["channel"].eq("worker_hours")].iloc[0]
    check("filtered base row count is exactly 10,732", len(base) == EXPECTED_N, len(base), EXPECTED_N)
    check(
        "workers times disruption_hours equals worker_hours within 1e-6",
        STATE["max_product_difference"] <= 1e-6,
        STATE["max_product_difference"],
        "<=1e-6",
    )
    check(
        "recomputed joint Gini matches 12c to 6 decimals",
        round(float(joint["gini"]), 6) == round(EXPECTED_GINI, 6),
        joint["gini"],
        EXPECTED_GINI,
    )
    check(
        "recomputed top 1 percent share matches 12c to 6 decimals",
        round(float(joint["top_1pct_contribution"]), 6) == round(EXPECTED_TOP1, 6),
        joint["top_1pct_contribution"],
        EXPECTED_TOP1,
    )
    check(
        "recomputed top 5 percent share matches 12c to 6 decimals",
        round(float(joint["top_5pct_contribution"]), 6) == round(EXPECTED_TOP5, 6),
        joint["top_5pct_contribution"],
        EXPECTED_TOP5,
    )
    gini_boot = bootstrap.loc[bootstrap["metric"].eq("gini")].iloc[0]
    check(
        "joint Gini point estimate falls within bootstrap 95 percent CI",
        gini_boot["ci_lower_95"] <= gini_boot["point_estimate"] <= gini_boot["ci_upper_95"],
        gini_boot["point_estimate"],
        f"[{gini_boot['ci_lower_95']}, {gini_boot['ci_upper_95']}]",
    )
    protected_after = protected_hashes()
    check(
        "protected 12c input hashes unchanged",
        protected_after == STATE["protected_before"],
        protected_after == STATE["protected_before"],
        True,
    )
    check(
        "bootstrap settings are fixed and complete",
        (bootstrap["n_bootstrap"].eq(N_BOOTSTRAP).all())
        and (bootstrap["random_seed"].eq(RANDOM_SEED).all()),
        f"n={bootstrap['n_bootstrap'].unique().tolist()}, seed={bootstrap['random_seed'].unique().tolist()}",
        f"n={N_BOOTSTRAP}, seed={RANDOM_SEED}",
    )
    check(
        "scenario pull-through retains 11 source rows plus two summaries",
        len(STATE["scenario_source"]) == 11 and len(STATE["scenario_summary"]) == 13,
        f"{len(STATE['scenario_source'])}+2",
        "11+2",
    )
    check(
        "analysis remains in person-hours and excludes cost",
        "cost" not in base.columns and "cost" not in decomposition["channel"].tolist(),
        list(base.columns),
        "workers, disruption_hours, worker_hours only",
    )
    assertions_df = pd.DataFrame(assertions)
    write_csv(AUDIT_OUT / "17_validation_assertions.csv", assertions_df)
    if not assertions_df["passed"].all():
        raise AssertionError(
            "Analysis 17 validation failed:\n"
            + assertions_df.loc[~assertions_df["passed"]].to_string(index=False)
        )
    STATE["assertions"] = assertions_df
    return {
        "assertions": len(assertions_df),
        "passed": int(assertions_df["passed"].sum()),
        "failed": 0,
    }


def write_source_inventory() -> dict:
    rows = []
    for path, role in [
        (OFFICE_RECORDS, "Sole computational entry point; selected 12c event-level records"),
        (SCENARIO_COMPARISON, "Read-only pull-through of existing 12c specification scenarios"),
    ]:
        rows.append(
            {
                "source_path": str(path.relative_to(ROOT)),
                "role": role,
                "size_bytes": path.stat().st_size,
                "sha256_before": STATE["protected_before"][str(path.relative_to(ROOT))],
                "sha256_after": sha256(path),
                "unchanged": STATE["protected_before"][str(path.relative_to(ROOT))] == sha256(path),
            }
        )
    inventory = pd.DataFrame(rows)
    write_csv(AUDIT_OUT / "17_source_inventory.csv", inventory)
    return {"sources": len(inventory), "all_unchanged": bool(inventory["unchanged"].all())}


def write_reports() -> dict:
    decomposition = STATE["decomposition"].set_index("channel")
    bootstrap = STATE["bootstrap"].set_index("metric")
    scenarios = STATE["scenario_summary"]
    spearman = STATE["spearman"]

    joint = decomposition.loc["worker_hours"]
    population = decomposition.loc["workers"]
    duration = decomposition.loc["disruption_hours"]
    gini_boot = bootstrap.loc["gini"]
    top1_boot = bootstrap.loc["top_1pct_contribution"]
    top5_boot = bootstrap.loc["top_5pct_contribution"]
    scenario_rows = scenarios.loc[
        ~scenarios["scenario"].isin(["min_across_scenarios", "max_across_scenarios"])
    ]

    notes = f"""# Analysis 17: Office burden-concentration sensitivity and uncertainty

## Scope and lineage

Analysis 17 reads only the final Version 12c office incident records and filters to `scenario = {SCENARIO}` with `valid_population_and_time = True`, yielding exactly {EXPECTED_N:,} incidents. It does not rerun, alter or re-derive Version 12c, Version 13, Version 14 or Analysis 16. All results remain in person-hours; monetary cost is out of scope.

## Task A: descriptive population-duration decomposition

The joint office burden is `worker_hours = workers × disruption_hours`. Exact multiplication was verified for every record within an observed maximum absolute difference of {STATE['max_product_difference']:.3e}.

| Channel | Gini | Top 1% contribution | Top 5% contribution | Coefficient of variation |
|---|---:|---:|---:|---:|
| Joint worker-hours | {joint['gini']:.6f} | {joint['top_1pct_contribution']:.2f}% | {joint['top_5pct_contribution']:.2f}% | {joint['coefficient_of_variation']:.3f} |
| Workers (population channel) | {population['gini']:.6f} | {population['top_1pct_contribution']:.2f}% | {population['top_5pct_contribution']:.2f}% | {population['coefficient_of_variation']:.3f} |
| Disruption hours (duration channel) | {duration['gini']:.6f} | {duration['top_1pct_contribution']:.2f}% | {duration['top_5pct_contribution']:.2f}% | {duration['coefficient_of_variation']:.3f} |

The Spearman rank correlation between workers and disruption hours is {spearman:.4f}. This near-zero descriptive association indicates that high-population and long-duration incidents are not generally the same ranked incidents. Population has substantially greater marginal dispersion than duration, while their multiplicative joint burden is more concentrated than either channel alone. This is descriptive comparison, not a causal or regression-based decomposition.

## Task B: resampling uncertainty

Using 10,000 incident-level bootstrap resamples of size {EXPECTED_N:,}, with replacement and fixed NumPy seed {RANDOM_SEED}, the worker-hours Gini is {joint['gini']:.6f}. Its percentile 95% interval is [{gini_boot['ci_lower_95']:.6f}, {gini_boot['ci_upper_95']:.6f}], with bootstrap standard error {gini_boot['bootstrap_se']:.6f}. The headline point estimate lies inside this interval.

The top-1% burden share is {joint['top_1pct_contribution']:.2f}% with a 95% bootstrap interval of [{top1_boot['ci_lower_95']:.2f}%, {top1_boot['ci_upper_95']:.2f}%]. The top-5% share is {joint['top_5pct_contribution']:.2f}% with a 95% interval of [{top5_boot['ci_lower_95']:.2f}%, {top5_boot['ci_upper_95']:.2f}%].

These intervals describe resampling stability of the observed 10,732 incidents. They are not a claim that the incidents form a probability sample from a formally defined larger population, and they do not establish generalisability to another city or period.

## Task C: existing specification uncertainty

The 11 pre-existing Version 12c scenarios are pulled through without recomputation. Their Gini coefficients range from {scenario_rows['gini'].min():.4f} to {scenario_rows['gini'].max():.4f}; top-1% shares range from {scenario_rows['top_1pct_contribution'].min():.2f}% to {scenario_rows['top_1pct_contribution'].max():.2f}%, and top-5% shares range from {scenario_rows['top_5pct_contribution'].min():.2f}% to {scenario_rows['top_5pct_contribution'].max():.2f}%.

Task C and Task B represent different uncertainty concepts:

- **Specification uncertainty:** variation produced by existing, defensible Version 12c population-replacement assumptions.
- **Resampling uncertainty:** variation from repeatedly resampling the observed incident records under the fixed selected specification.

## What this analysis supports

The headline concentration result is reproduced exactly. Population is the more dispersed marginal channel, duration is less dispersed, and the joint multiplicative burden is the most concentrated. The result remains substantively concentrated across all existing Version 12c specification scenarios and is precisely estimated under the stated bootstrap-resampling procedure.

## What this analysis does not support

No causal mechanism is tested. The analysis does not explain why burden is concentrated, does not establish that the pattern would hold in another period or city, and does not add claims about individual incidents or buildings. The bootstrap interval is not a design-based population confidence interval.

## Suggested English dissertation wording

### Methods

“For the 10,732 office incidents with valid population and duration estimates under the selected Version 12c specification, concentration was compared across the population channel, duration channel and their multiplicative worker-hour outcome using a common rank-based Gini and top-share definition. Sampling-style uncertainty was assessed using 10,000 incident-level bootstrap resamples with replacement and a fixed random seed of 12,345. Existing Version 12c scenario results were carried forward unchanged to distinguish specification uncertainty from resampling uncertainty.”

### Results

“Worker-hours were more concentrated (Gini = {joint['gini']:.3f}) than either estimated workers alone (Gini = {population['gini']:.3f}) or disruption duration alone (Gini = {duration['gini']:.3f}). Workers and duration had little rank association (Spearman ρ = {spearman:.3f}). The bootstrap 95% interval around the worker-hour Gini was {gini_boot['ci_lower_95']:.3f}–{gini_boot['ci_upper_95']:.3f}, while the existing specification scenarios produced Ginis from {scenario_rows['gini'].min():.3f} to {scenario_rows['gini'].max():.3f}.”

### Discussion

“The concentration finding is not dependent on one population-replacement specification and is stable under incident-level resampling. However, the analysis is descriptive: it does not identify a causal source of concentration or establish external validity beyond the observed London period.”
"""
    write_text(OUT / "17_methodology_results_notes.md", notes)

    qa = f"""ANALYSIS 17 QUALITY ASSURANCE REPORT
Technical status: FULL SUCCESS

LINEAGE
- Sole computational input: {OFFICE_RECORDS.relative_to(ROOT)}
- Scenario pull-through source: {SCENARIO_COMPARISON.relative_to(ROOT)}
- Upstream recomputation: none.
- Version 13, Version 14 and Analysis 16 are not computational inputs.

BASE VALIDATION
- Source rows: 11,308.
- Selected scenario and valid population/time rows: {len(STATE['base']):,} (PASS).
- Maximum absolute difference workers × disruption_hours versus worker_hours: {STATE['max_product_difference']:.3e} (PASS; tolerance 1e-6).

HEADLINE REPRODUCTION
- Gini: {joint['gini']:.15f} (expected {EXPECTED_GINI:.15f}; PASS).
- Top 1% contribution: {joint['top_1pct_contribution']:.15f}% (expected {EXPECTED_TOP1:.15f}%; PASS).
- Top 5% contribution: {joint['top_5pct_contribution']:.15f}% (expected {EXPECTED_TOP5:.15f}%; PASS).

BOOTSTRAP
- Resamples: {N_BOOTSTRAP:,}; sample size per resample: {EXPECTED_N:,}; replacement: yes.
- NumPy random seed: {RANDOM_SEED}.
- Same resamples used for Gini, top 1% and top 5%.
- Gini point estimate inside percentile 95% CI: PASS.

PROTECTED INPUTS
- Source hashes before and after execution are identical: PASS.

INTERPRETATION BOUNDARIES
- Channel comparison is descriptive, not causal.
- Bootstrap CI describes resampling stability, not a design-based population interval.
- Scenario range is existing specification uncertainty and was not recomputed.
- No external-validity claim is made for other cities or periods.
- No incident-level or building-level disclosure output is generated.
"""
    write_text(OUT / "17_quality_assurance_report.txt", qa)

    summary = {
        "technical_execution_status": "FULL SUCCESS",
        "analysis_number": 17,
        "base_incident_count": len(STATE["base"]),
        "scenario": SCENARIO,
        "joint_worker_hours_gini": float(joint["gini"]),
        "population_workers_gini": float(population["gini"]),
        "duration_hours_gini": float(duration["gini"]),
        "joint_top_1pct_contribution_percent": float(joint["top_1pct_contribution"]),
        "joint_top_5pct_contribution_percent": float(joint["top_5pct_contribution"]),
        "workers_duration_spearman": float(spearman),
        "population_coefficient_of_variation": float(population["coefficient_of_variation"]),
        "duration_coefficient_of_variation": float(duration["coefficient_of_variation"]),
        "bootstrap_n": N_BOOTSTRAP,
        "bootstrap_random_seed": RANDOM_SEED,
        "gini_bootstrap_se": float(gini_boot["bootstrap_se"]),
        "gini_ci_lower_95": float(gini_boot["ci_lower_95"]),
        "gini_ci_upper_95": float(gini_boot["ci_upper_95"]),
        "scenario_gini_min_existing_12c": float(scenario_rows["gini"].min()),
        "scenario_gini_max_existing_12c": float(scenario_rows["gini"].max()),
        "validation_assertions": len(STATE["assertions"]),
        "validation_failures": 0,
        "protected_inputs_unchanged": True,
        "notebook_status": "pending parent execution audit",
        "methods_results_writing_status": "READY WITH REPORTED INTERPRETATION BOUNDARIES",
    }
    write_text(OUT / "17_run_summary.json", json.dumps(summary, indent=2))
    STATE["run_summary"] = summary
    return summary


def write_manifest() -> dict:
    rows = []
    for path in sorted(OUT.rglob("*")):
        if path.is_file() and path.name != "17_output_manifest.txt":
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
    text = "\n".join(
        ["relative_path\tsize_bytes\tsha256"]
        + [f"{row['relative_path']}\t{row['size_bytes']}\t{row['sha256']}" for row in rows]
    )
    write_text(OUT / "17_output_manifest.txt", text)
    return {"manifested_files": len(rows)}


def create_notebook() -> None:
    import nbformat as nbf

    nb = nbf.v4.new_notebook(
        metadata={
            "kernelspec": {
                "display_name": "codex-python-12c",
                "language": "python",
                "name": "codex-python-12c",
            },
            "language_info": {"name": "python", "version": platform.python_version()},
        }
    )
    cells = [
        nbf.v4.new_markdown_cell(
            "# Analysis 17: Office burden-concentration sensitivity and uncertainty\n\n"
            "Population/duration channel comparison, incident-level bootstrap uncertainty, and read-only pull-through of existing Version 12c scenarios."
        ),
        nbf.v4.new_code_cell(
            "import importlib.util\n"
            "from pathlib import Path\n"
            "ROOT = Path.cwd()\n"
            "spec = importlib.util.spec_from_file_location('analysis17', ROOT/'notebooks'/'17_office_burden_concentration_sensitivity_uncertainty_builder.py')\n"
            "a17 = importlib.util.module_from_spec(spec)\n"
            "spec.loader.exec_module(a17)\n"
            "initialisation = a17.initialise()\n"
            "initialisation"
        ),
        nbf.v4.new_markdown_cell("## Sole entry point and exact base filter"),
        nbf.v4.new_code_cell("base_audit = a17.load_base()\nbase_audit"),
        nbf.v4.new_markdown_cell("## Task A: population and duration channels"),
        nbf.v4.new_code_cell("decomposition = a17.decompose_channels()\ndecomposition"),
        nbf.v4.new_markdown_cell("## Task B: 10,000-resample bootstrap"),
        nbf.v4.new_code_cell("bootstrap = a17.bootstrap_headline()\nbootstrap"),
        nbf.v4.new_markdown_cell("## Task C: existing Version 12c scenario range"),
        nbf.v4.new_code_cell("scenario_pull_through = a17.pull_through_scenarios()\nscenario_pull_through"),
        nbf.v4.new_markdown_cell("## Validation, source inventory and reporting"),
        nbf.v4.new_code_cell(
            "validation = a17.validate()\n"
            "source_inventory = a17.write_source_inventory()\n"
            "run_summary = a17.write_reports()\n"
            "manifest = a17.write_manifest()\n"
            "validation, source_inventory, run_summary, manifest"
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
    executed_copy = NOTEBOOK_OUT / "17_office_burden_concentration_sensitivity_uncertainty_executed.ipynb"
    nbformat.write(executed, executed_copy)
    code_cells = [cell for cell in executed.cells if cell.cell_type == "code"]
    failed = sum(
        any(output.get("output_type") == "error" for output in cell.get("outputs", []))
        for cell in code_cells
    )
    audit = pd.DataFrame(
        [
            {
                "kernel_name": "codex-python-12c",
                "python_version": platform.python_version(),
                "code_cell_count": len(code_cells),
                "executed_code_cell_count": sum(
                    cell.get("execution_count") is not None for cell in code_cells
                ),
                "failed_code_cell_count": failed,
                "runtime_seconds": runtime,
                "executed_notebook": str(executed_copy.relative_to(ROOT)),
            }
        ]
    )
    write_csv(AUDIT_OUT / "17_notebook_execution_audit.csv", audit)
    summary_path = OUT / "17_run_summary.json"
    summary = json.loads(summary_path.read_text(encoding="utf-8"))
    summary.update(
        {
            "notebook_status": "FULLY EXECUTED",
            "notebook_code_cell_count": len(code_cells),
            "notebook_executed_code_cell_count": int(audit.iloc[0]["executed_code_cell_count"]),
            "notebook_failed_code_cell_count": failed,
            "notebook_runtime_seconds": runtime,
        }
    )
    write_text(summary_path, json.dumps(summary, indent=2))
    write_manifest()
    if failed:
        raise RuntimeError(f"Executed notebook contains {failed} failed code cells.")
    return summary


def run_pipeline() -> dict:
    initialise()
    load_base()
    decompose_channels()
    bootstrap_headline()
    pull_through_scenarios()
    validate()
    write_source_inventory()
    summary = write_reports()
    write_manifest()
    return summary


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--execute", action="store_true")
    args = parser.parse_args()
    result = execute_notebook() if args.execute else run_pipeline()
    print(json.dumps(result, indent=2))


if __name__ == "__main__":
    main()
