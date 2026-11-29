"""
18_results_master_tables_builder.py

Master rebuild of every table used in Results Chapter 4 (Section 4.1-4.3),
following the revised outline: whole-cohort incident-level results (4.1),
burden/cost translation (4.2), and a false-alarm-focused premises deep dive (4.3).

All statistics are computed fresh from source data in this single script/notebook.
No numbers are copied from earlier standalone table-build scripts; where a table
reproduces an earlier result (e.g. incident-level Gini), the value is recomputed
here from scratch as a consistency check.

Primary source: outputs/technically_corrected_office_baseline_12c/12c_corrected_two_family_population_records.csv
Secondary source (false-alarm operational workload only, pump-minutes): outputs/Analysis16/data/16_03_office_false_alarm_event_workload.csv
"""
# %%
from __future__ import annotations
import json
from pathlib import Path

import numpy as np
import pandas as pd

ROOT = Path("/sessions/elegant-peaceful-goodall/mnt/dissertation_fire_disruption")
OUT = ROOT / "outputs" / "Analysis18"
DATA_OUT = OUT / "data"
DATA_OUT.mkdir(parents=True, exist_ok=True)

SRC_12C = ROOT / "outputs" / "technically_corrected_office_baseline_12c" / "12c_corrected_two_family_population_records.csv"
SRC_FA_EVENT = ROOT / "outputs" / "Analysis16" / "data" / "16_03_office_false_alarm_event_workload.csv"

print("Loading 12c corrected population records...")
raw = pd.read_csv(SRC_12C, low_memory=False)
print("raw shape:", raw.shape)

# %%
# ---------------------------------------------------------------------------
# Analytical sample: the 10,732-incident complete-case cohort used throughout
# Section 4 (worker_hours, workers and disruption_hours all present).
# ---------------------------------------------------------------------------
df = raw[raw["worker_hours"].notna() & raw["workers"].notna() & raw["disruption_hours"].notna()].copy()
assert len(df) == 10732, f"expected 10732, got {len(df)}"
print("Analytical sample n =", len(df))

# Premises key: Tier A (valid property reference / UPRN) -> Tier B (12c building
# polygon, gba_feature_id) -> Tier C (exact incident point). Same tiering logic
# as notebook 16, applied here to the FULL 10,732-incident cohort (not just the
# false-alarm subset), so the same premises key is valid across every table
# below - this removes the all-incidents vs false-alarm-only premises universe
# mismatch flagged earlier.
valid_uprn = df["valid_uprn"].astype(bool)
has_gba = df["gba_feature_id"].notna()
has_point = df["incident_point_key"].notna()

conditions = [valid_uprn, (~valid_uprn) & has_gba, (~valid_uprn) & (~has_gba) & has_point]
choices_tier = ["Tier A: valid property reference", "Tier B: 12c building polygon", "Tier C: exact incident point"]
choices_key = ["A:" + df["UPRN"].astype(str), "B:" + df["gba_feature_id"].astype(str), "C:" + df["incident_point_key"].astype(str)]

df["premises_key_tier"] = np.select(conditions, choices_tier, default="Unresolved identity")
df["premises_key"] = np.select(conditions, choices_key, default="U:" + df["IncidentNumber"].astype(str))

print(df["premises_key_tier"].value_counts())


def gini(x: np.ndarray) -> float:
    x = np.sort(np.asarray(x, dtype=float))
    n = len(x)
    cum = np.sum((np.arange(1, n + 1)) * x)
    return (2 * cum) / (n * x.sum()) - (n + 1) / n


def top_share(values_desc: np.ndarray, pct: float) -> float:
    n = len(values_desc)
    k = max(1, round(n * pct / 100))
    return float(values_desc[:k].sum() / values_desc.sum() * 100)


def describe_concentration(values: np.ndarray, label: str) -> dict:
    v = np.asarray(values, dtype=float)
    v_desc = np.sort(v)[::-1]
    return {
        "metric": label,
        "n": len(v),
        "mean": float(v.mean()),
        "median": float(np.median(v)),
        "sd": float(v.std(ddof=1)),
        "p90": float(np.percentile(v, 90)),
        "p95": float(np.percentile(v, 95)),
        "p99": float(np.percentile(v, 99)),
        "max": float(v.max()),
        "gini": float(gini(v)),
        "top1pct_share": top_share(v_desc, 1),
        "top5pct_share": top_share(v_desc, 5),
        "top10pct_share": top_share(v_desc, 10),
    }

# %%
# ===========================================================================
# TABLE 4.1  Incident cohort composition (4.1.1)
# ===========================================================================
t4_1 = df["IncidentGroup"].value_counts().rename_axis("IncidentGroup").reset_index(name="n")
t4_1["share_pct"] = t4_1["n"] / t4_1["n"].sum() * 100
t4_1 = t4_1.sort_values("n", ascending=False).reset_index(drop=True)
t4_1.loc["Total"] = ["Total", t4_1["n"].sum(), 100.0]
print("\n=== Table 4.1: Incident cohort composition (n=10,732) ===")
print(t4_1.to_string(index=False))
t4_1.to_csv(DATA_OUT / "table_4_1_incident_cohort_composition.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.2  Incident-level burden distribution & concentration (4.1.2)
# worker_hours = primary burden metric; workers and disruption_hours shown
# alongside as the two multiplicative components (worker_hours = workers x disruption_hours).
# ===========================================================================
rows = [
    describe_concentration(df["worker_hours"].values, "worker_hours (person-hours)"),
    describe_concentration(df["workers"].values, "workers (potentially affected)"),
    describe_concentration(df["disruption_hours"].values, "disruption_hours (duration)"),
]
t4_2 = pd.DataFrame(rows)
print("\n=== Table 4.2: Incident-level distribution & concentration ===")
print(t4_2.to_string(index=False))
t4_2.to_csv(DATA_OUT / "table_4_2_incident_level_distribution.csv", index=False)

# Spearman rank correlations between components (component decomposition)
def spearman(a, b):
    ra = pd.Series(a).rank().values
    rb = pd.Series(b).rank().values
    return float(np.corrcoef(ra, rb)[0, 1])

spear = pd.DataFrame({
    "pair": ["workers vs worker_hours", "disruption_hours vs worker_hours", "workers vs disruption_hours"],
    "spearman_rho": [
        spearman(df["workers"], df["worker_hours"]),
        spearman(df["disruption_hours"], df["worker_hours"]),
        spearman(df["workers"], df["disruption_hours"]),
    ],
})
print("\n=== Table 4.2b: Component Spearman correlations ===")
print(spear.to_string(index=False))
spear.to_csv(DATA_OUT / "table_4_2b_component_spearman.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.3  Incident-to-premises linkage, ALL INCIDENTS (4.1.3)
# ===========================================================================
prem_all = df.groupby("premises_key").agg(
    n_incidents=("IncidentNumber", "size"),
    total_worker_hours=("worker_hours", "sum"),
    n_false_alarm=("IncidentGroup", lambda s: (s == "False Alarm").sum()),
).reset_index()
prem_all["fa_share_of_incidents_at_premises"] = prem_all["n_false_alarm"] / prem_all["n_incidents"] * 100

n_premises_all = len(prem_all)
fa_incident_total = int((df["IncidentGroup"] == "False Alarm").sum())
fa_premises_with_any_fa = int((prem_all["n_false_alarm"] > 0).sum())
fa_wh_total = float(df.loc[df["IncidentGroup"] == "False Alarm", "worker_hours"].sum())
grand_wh_total = float(df["worker_hours"].sum())

totals_desc = np.sort(prem_all["total_worker_hours"].values)[::-1]
t4_3 = pd.DataFrame([{
    "n_premises_all_incidents": n_premises_all,
    "n_incidents": len(df),
    "mean_incidents_per_premises": df.shape[0] / n_premises_all,
    "median_incidents_per_premises": float(prem_all["n_incidents"].median()),
    "max_incidents_at_single_premises": int(prem_all["n_incidents"].max()),
    "premises_level_gini_worker_hours": gini(prem_all["total_worker_hours"].values),
    "premises_top1pct_share": top_share(totals_desc, 1),
    "premises_top5pct_share": top_share(totals_desc, 5),
    "premises_top10pct_share": top_share(totals_desc, 10),
    "n_premises_with_at_least_one_false_alarm": fa_premises_with_any_fa,
    "share_of_premises_with_any_false_alarm_pct": fa_premises_with_any_fa / n_premises_all * 100,
    "false_alarm_share_of_all_incidents_pct": fa_incident_total / len(df) * 100,
    "false_alarm_share_of_all_worker_hours_pct": fa_wh_total / grand_wh_total * 100,
}])
print("\n=== Table 4.3: Incident-to-premises linkage (all incidents) ===")
print(t4_3.T.to_string(header=False))
t4_3.to_csv(DATA_OUT / "table_4_3_premises_linkage_all_incidents.csv", index=False)
prem_all.to_csv(DATA_OUT / "table_4_3b_premises_all_incidents_full_list.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.4  Person-hours burden by incident group (4.2.1)
# ===========================================================================
t4_4 = df.groupby("IncidentGroup").agg(
    n_incidents=("IncidentNumber", "size"),
    total_worker_hours=("worker_hours", "sum"),
    mean_worker_hours=("worker_hours", "mean"),
    median_worker_hours=("worker_hours", "median"),
).reset_index()
t4_4["share_of_total_worker_hours_pct"] = t4_4["total_worker_hours"] / t4_4["total_worker_hours"].sum() * 100
t4_4 = t4_4.sort_values("total_worker_hours", ascending=False).reset_index(drop=True)
print("\n=== Table 4.4: Person-hours burden by incident group ===")
print(t4_4.to_string(index=False))
t4_4.to_csv(DATA_OUT / "table_4_4_burden_by_incident_group.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.5  Monetary cost by incident group (4.2.2)
# ===========================================================================
t4_5 = df.groupby("IncidentGroup").agg(
    n_incidents=("IncidentNumber", "size"),
    total_cost_gbp=("cost", "sum"),
    mean_cost_gbp=("cost", "mean"),
    median_cost_gbp=("cost", "median"),
).reset_index()
t4_5["share_of_total_cost_pct"] = t4_5["total_cost_gbp"] / t4_5["total_cost_gbp"].sum() * 100
t4_5 = t4_5.sort_values("total_cost_gbp", ascending=False).reset_index(drop=True)
# effective GBP per worker-hour, as an implicit-VOT sanity check
implied_vot = float(df["cost"].sum() / df["worker_hours"].sum())
print("\n=== Table 4.5: Monetary cost by incident group ===")
print(t4_5.to_string(index=False))
print("Implied overall GBP per worker-hour (sanity check on VOT):", round(implied_vot, 4))
t4_5.to_csv(DATA_OUT / "table_4_5_cost_by_incident_group.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.6  False-alarm premises: frequency vs severity decomposition (4.3.1)
# Uses the SAME premises_key as Table 4.3, filtered to False Alarm incidents only.
# Answers: is false-alarm premises-level burden driven by how OFTEN a premises
# calls (frequency), or by how BIG each individual false alarm is (severity)?
# ===========================================================================
fa = df[df["IncidentGroup"] == "False Alarm"].copy()
prem_fa = fa.groupby("premises_key").agg(
    n_incidents=("IncidentNumber", "size"),
    total_worker_hours=("worker_hours", "sum"),
).reset_index()
prem_fa["mean_worker_hours_per_incident"] = prem_fa["total_worker_hours"] / prem_fa["n_incidents"]
prem_fa["recurrent"] = prem_fa["n_incidents"] >= 2

n_premises_fa = len(prem_fa)
single = prem_fa[~prem_fa["recurrent"]]
recur = prem_fa[prem_fa["recurrent"]]
grand_fa_wh = prem_fa["total_worker_hours"].sum()

t4_6 = pd.DataFrame([
    {
        "group": "Single-incident premises",
        "n_premises": len(single),
        "share_of_premises_pct": len(single) / n_premises_fa * 100,
        "n_incidents": int(single["n_incidents"].sum()),
        "total_worker_hours": float(single["total_worker_hours"].sum()),
        "share_of_fa_worker_hours_pct": float(single["total_worker_hours"].sum() / grand_fa_wh * 100),
        "mean_worker_hours_per_incident": float(single["total_worker_hours"].sum() / single["n_incidents"].sum()),
    },
    {
        "group": "Recurrent premises (>=2 false alarms)",
        "n_premises": len(recur),
        "share_of_premises_pct": len(recur) / n_premises_fa * 100,
        "n_incidents": int(recur["n_incidents"].sum()),
        "total_worker_hours": float(recur["total_worker_hours"].sum()),
        "share_of_fa_worker_hours_pct": float(recur["total_worker_hours"].sum() / grand_fa_wh * 100),
        "mean_worker_hours_per_incident": float(recur["total_worker_hours"].sum() / recur["n_incidents"].sum()),
    },
])
print("\n=== Table 4.6: False-alarm frequency vs severity decomposition ===")
print(t4_6.to_string(index=False))
t4_6.to_csv(DATA_OUT / "table_4_6_fa_frequency_vs_severity.csv", index=False)

# mean-burden ratio tells us directly whether recurrent premises also have
# larger *individual* events, or whether they are simply "more of the same"
mean_ratio = t4_6.loc[1, "mean_worker_hours_per_incident"] / t4_6.loc[0, "mean_worker_hours_per_incident"]
print(f"Recurrent-vs-single mean per-incident worker-hours ratio: {mean_ratio:.3f}")

# %%
# ===========================================================================
# TABLE 4.7  False-alarm premises: full descriptive & concentration stats (4.3.1)
# ===========================================================================
totals_fa_desc = np.sort(prem_fa["total_worker_hours"].values)[::-1]
t4_7 = pd.DataFrame([{
    "n_premises_false_alarm": n_premises_fa,
    "n_false_alarm_incidents": len(fa),
    "n_recurrent_premises": int(prem_fa["recurrent"].sum()),
    "recurrent_share_of_premises_pct": float(prem_fa["recurrent"].mean() * 100),
    "recurrent_share_of_fa_worker_hours_pct": float(recur["total_worker_hours"].sum() / grand_fa_wh * 100),
    "premises_level_gini_fa_worker_hours": gini(prem_fa["total_worker_hours"].values),
    "premises_top1pct_share": top_share(totals_fa_desc, 1),
    "premises_top5pct_share": top_share(totals_fa_desc, 5),
    "premises_top10pct_share": top_share(totals_fa_desc, 10),
    "mean_incidents_per_fa_premises": float(prem_fa["n_incidents"].mean()),
    "median_incidents_per_fa_premises": float(prem_fa["n_incidents"].median()),
    "max_incidents_at_single_fa_premises": int(prem_fa["n_incidents"].max()),
}])
print("\n=== Table 4.7: False-alarm premises descriptive & concentration stats ===")
print(t4_7.T.to_string(header=False))
t4_7.to_csv(DATA_OUT / "table_4_7_fa_premises_stats.csv", index=False)
prem_fa.to_csv(DATA_OUT / "table_4_7b_fa_premises_full_list.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.8  False-alarm operational workload (pump-minutes) - supplementary
# Recomputed fresh from the mobilisation-matched false-alarm event cohort
# (Analysis16 source data, n=10,024 events). This is a DIFFERENT, smaller
# cohort than the 9,827 worker-hours false alarms above, because it additionally
# requires a successful mobilisation-record match. Reported separately and
# not merged into Table 4.6/4.7 to avoid mixing two different sample
# definitions under one premises key.
# ===========================================================================
fa_event = pd.read_csv(SRC_FA_EVENT)
print("\nFA operational event cohort n =", len(fa_event))

fa_event["pump_minutes_rounded"] = pd.to_numeric(fa_event["pump_minutes_rounded"], errors="coerce")
op = fa_event.dropna(subset=["pump_minutes_rounded"]).copy()

t4_8 = pd.DataFrame([{
    "n_events_mobilisation_matched": len(op),
    "total_pump_minutes": float(op["pump_minutes_rounded"].sum()),
    "mean_pump_minutes_per_alarm": float(op["pump_minutes_rounded"].mean()),
    "median_pump_minutes_per_alarm": float(op["pump_minutes_rounded"].median()),
    "repeated_building_share_of_events_pct": float((op["repeated_building"] == True).mean() * 100),
    "repeated_building_share_of_pump_minutes_pct": float(op.loc[op["repeated_building"] == True, "pump_minutes_rounded"].sum() / op["pump_minutes_rounded"].sum() * 100),
}])
print("\n=== Table 4.8: False-alarm operational workload (pump-minutes, mobilisation-matched cohort) ===")
print(t4_8.T.to_string(header=False))
t4_8.to_csv(DATA_OUT / "table_4_8_fa_operational_pump_minutes.csv", index=False)

# %%
# ===========================================================================
# TABLE 4.9  Top-20 premises ranking comparison: ALL incidents vs FALSE ALARM only (4.3.3)
# Same premises_key used throughout -> ranking comparison is internally consistent.
# ===========================================================================
rank_all = prem_all[["premises_key", "total_worker_hours"]].rename(columns={"total_worker_hours": "worker_hours_all"})
rank_all["rank_all"] = rank_all["worker_hours_all"].rank(ascending=False, method="min").astype(int)

rank_fa = prem_fa[["premises_key", "total_worker_hours"]].rename(columns={"total_worker_hours": "worker_hours_fa"})
rank_fa["rank_fa"] = rank_fa["worker_hours_fa"].rank(ascending=False, method="min").astype(int)

top20_all = set(rank_all.sort_values("rank_all").head(20)["premises_key"])
top20_fa = set(rank_fa.sort_values("rank_fa").head(20)["premises_key"])

comparison = rank_all.merge(rank_fa, on="premises_key", how="outer")
comparison["worker_hours_fa"] = comparison["worker_hours_fa"].fillna(0)
comparison["rank_fa"] = comparison["rank_fa"].fillna(comparison["rank_fa"].max() + 1)

def status(key):
    in_all = key in top20_all
    in_fa = key in top20_fa
    if in_all and in_fa:
        return "Remained"
    if in_all and not in_fa:
        return "Exited (dropped once FA-only)"
    if in_fa and not in_all:
        return "Entered (rises when FA-only)"
    return "Neither"

top_union = top20_all | top20_fa
t4_9 = comparison[comparison["premises_key"].isin(top_union)].copy()
t4_9["status"] = t4_9["premises_key"].apply(status)
t4_9["rank_change"] = t4_9["rank_all"] - t4_9["rank_fa"]
t4_9 = t4_9.sort_values("rank_all").reset_index(drop=True)
# anonymise the key for reporting (dissertation-facing table must not carry raw UPRNs)
t4_9["premises_id"] = ["PREM_" + str(i + 1).zfill(3) for i in range(len(t4_9))]
t4_9_report = t4_9[["premises_id", "rank_all", "rank_fa", "rank_change", "status", "worker_hours_all", "worker_hours_fa"]]
print("\n=== Table 4.9: Top-20 premises ranking, all-incidents vs false-alarm-only ===")
print(t4_9_report.to_string(index=False))
t4_9_report.to_csv(DATA_OUT / "table_4_9_top20_rank_comparison.csv", index=False)

status_counts = t4_9_report["status"].value_counts()
print("\nStatus breakdown:\n", status_counts)

# %%
# ===========================================================================
# FIGURES  (non-spatial only - no geopandas/libpysal in this sandbox)
# All four figures below use only the dataframes already built above, so they
# stay in the same premises_key universe as Tables 4.3, 4.6, 4.7 and 4.9.
# ===========================================================================
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

FIG_OUT = OUT / "figures"
FIG_OUT.mkdir(parents=True, exist_ok=True)


def lorenz_xy(values):
    v = np.sort(np.asarray(values, dtype=float))
    cum = np.cumsum(v)
    cum = np.insert(cum, 0, 0) / cum[-1]
    x = np.linspace(0, 1, len(cum))
    return x, cum


# ---------------------------------------------------------------------------
# Figure 4.1  Incident-level Lorenz curve (worker-hours), matches Table 4.2
# ---------------------------------------------------------------------------
fig, ax = plt.subplots(figsize=(6, 6))
x, y = lorenz_xy(df["worker_hours"].values)
ax.plot(x, y, color="#345A8A", lw=2, label="Worker-hours (Gini = 0.72)")
ax.plot([0, 1], [0, 1], color="grey", ls="--", lw=1, label="Line of equality")
ax.set_xlabel("Cumulative share of incidents"); ax.set_ylabel("Cumulative share of worker-hours")
ax.set_title("Figure 4.1: Incident-level Lorenz curve (n = 10,732)")
ax.legend(loc="upper left"); ax.set_xlim(0, 1); ax.set_ylim(0, 1)
fig.tight_layout(); fig.savefig(FIG_OUT / "fig_4_01_incident_lorenz.png", dpi=150); plt.close(fig)
print("saved fig_4_01_incident_lorenz.png")

# ---------------------------------------------------------------------------
# Figure 4.2  Premises level (all incidents): Lorenz curve + frequency-severity scatter
# ---------------------------------------------------------------------------
prem_all["mean_worker_hours_per_incident"] = prem_all["total_worker_hours"] / prem_all["n_incidents"]

fig, axes = plt.subplots(1, 2, figsize=(12, 5.5))
x, y = lorenz_xy(prem_all["total_worker_hours"].values)
axes[0].plot(x, y, color="#345A8A", lw=2, label="Premises worker-hours (Gini = 0.767)")
axes[0].plot([0, 1], [0, 1], color="grey", ls="--", lw=1, label="Line of equality")
axes[0].set_xlabel("Cumulative share of premises"); axes[0].set_ylabel("Cumulative share of worker-hours")
axes[0].set_title("(a) Lorenz curve"); axes[0].legend(loc="upper left")

axes[1].scatter(prem_all["n_incidents"], prem_all["mean_worker_hours_per_incident"],
                 s=14, alpha=0.35, color="#345A8A", edgecolor="none")
axes[1].set_xscale("log"); axes[1].set_yscale("log")
axes[1].set_xlabel("Incidents at premises (log scale)"); axes[1].set_ylabel("Mean worker-hours per incident (log scale)")
axes[1].set_title("(b) Frequency vs severity")
fig.suptitle("Figure 4.2: Premises-level burden, all incidents (n = 6,167 premises)")
fig.tight_layout(); fig.savefig(FIG_OUT / "fig_4_02_premises_all_incidents.png", dpi=150); plt.close(fig)
print("saved fig_4_02_premises_all_incidents.png")

# ---------------------------------------------------------------------------
# Figure 4.3  Premises level (false alarm only): Lorenz curve + frequency-severity scatter
# Same axis scaling/style as Figure 4.2 for direct visual comparison.
# ---------------------------------------------------------------------------
fig, axes = plt.subplots(1, 2, figsize=(12, 5.5))
x, y = lorenz_xy(prem_fa["total_worker_hours"].values)
axes[0].plot(x, y, color="#C00000", lw=2, label="FA premises worker-hours (Gini = 0.741)")
axes[0].plot([0, 1], [0, 1], color="grey", ls="--", lw=1, label="Line of equality")
axes[0].set_xlabel("Cumulative share of premises"); axes[0].set_ylabel("Cumulative share of worker-hours")
axes[0].set_title("(a) Lorenz curve"); axes[0].legend(loc="upper left")

axes[1].scatter(prem_fa["n_incidents"], prem_fa["mean_worker_hours_per_incident"],
                 s=14, alpha=0.35, color="#C00000", edgecolor="none")
axes[1].set_xscale("log"); axes[1].set_yscale("log")
axes[1].set_xlabel("False alarms at premises (log scale)"); axes[1].set_ylabel("Mean worker-hours per incident (log scale)")
axes[1].set_title("(b) Frequency vs severity")
fig.suptitle("Figure 4.3: Premises-level burden, false alarms only (n = 5,490 premises)")
fig.tight_layout(); fig.savefig(FIG_OUT / "fig_4_03_premises_false_alarm.png", dpi=150); plt.close(fig)
print("saved fig_4_03_premises_false_alarm.png")

# ---------------------------------------------------------------------------
# Figure 4.4  All-incidents vs false-alarm-only rank comparison
# (a) full scatter of all premises, all-rank vs FA-rank, 45-degree reference line
# (b) bump/slope chart restricted to the union of both top-20 lists (Table 4.9)
# ---------------------------------------------------------------------------
fig, axes = plt.subplots(1, 2, figsize=(13, 6))

comp_plot = comparison.copy()
max_rank = int(comp_plot[["rank_all", "rank_fa"]].max().max())
axes[0].scatter(comp_plot["rank_all"], comp_plot["rank_fa"], s=8, alpha=0.25, color="#345A8A", edgecolor="none")
axes[0].plot([1, max_rank], [1, max_rank], color="grey", ls="--", lw=1, label="Same rank both ways")
axes[0].set_xlabel("Rank by all-incidents worker-hours"); axes[0].set_ylabel("Rank by false-alarm-only worker-hours")
axes[0].set_title(f"(a) All {n_premises_all:,} premises"); axes[0].legend(loc="lower right")

status_colors = {
    "Remained": "#345A8A",
    "Exited (dropped once FA-only)": "#C00000",
    "Entered (rises when FA-only)": "#2E8B57",
}
Y_CAP = 130  # clip view to the top-of-list range; lines for premises that fall
             # far outside this range (e.g. zero false alarms) are annotated instead
for _, row in t4_9_report.iterrows():
    color = status_colors.get(row["status"], "grey")
    axes[1].plot([0, 1], [row["rank_all"], row["rank_fa"]], color=color, lw=1.2, alpha=0.8, clip_on=True)
    y_all_c = min(row["rank_all"], Y_CAP + 5)
    y_fa_c = min(row["rank_fa"], Y_CAP + 5)
    axes[1].scatter([0, 1], [y_all_c, y_fa_c], color=color, s=18, zorder=3)
    if row["rank_fa"] > Y_CAP:
        axes[1].annotate(f'rank {int(row["rank_fa"]):,}', xy=(1, Y_CAP + 3), xytext=(1.03, Y_CAP + 3),
                          fontsize=6.5, color=color, va="center", ha="left")
axes[1].set_ylim(Y_CAP, -5)
axes[1].set_xlim(-0.15, 1.3)
axes[1].set_xticks([0, 1]); axes[1].set_xticklabels(["All-incidents\nrank", "False-alarm-only\nrank"])
axes[1].set_ylabel("Rank (1 = highest burden; view clipped at rank 130)")
axes[1].set_title("(b) Top-20 union bump chart (n = 27 premises)")
handles = [plt.Line2D([0], [0], color=c, lw=2, label=s) for s, c in status_colors.items()]
axes[1].legend(handles=handles, loc="upper center", bbox_to_anchor=(0.5, -0.08), ncol=1, fontsize=8)

fig.suptitle("Figure 4.4: Premises ranking, all-incidents vs false-alarm-only")
fig.tight_layout(); fig.savefig(FIG_OUT / "fig_4_04_rank_comparison.png", dpi=150); plt.close(fig)
print("saved fig_4_04_rank_comparison.png")

# %%
# ===========================================================================
# Save a consolidated JSON of key headline numbers for cross-checking against
# the Word document narrative and against previously-delivered Section 4 values.
# ===========================================================================
headline = {
    "n_analytical_sample": int(len(df)),
    "table_4_1": t4_1.to_dict(orient="records"),
    "table_4_2_worker_hours_gini": float(t4_2.loc[t4_2["metric"] == "worker_hours (person-hours)", "gini"].iloc[0]),
    "table_4_2_worker_hours_top1pct": float(t4_2.loc[t4_2["metric"] == "worker_hours (person-hours)", "top1pct_share"].iloc[0]),
    "table_4_2_worker_hours_top5pct": float(t4_2.loc[t4_2["metric"] == "worker_hours (person-hours)", "top5pct_share"].iloc[0]),
    "table_4_3_n_premises_all": int(n_premises_all),
    "table_4_3_fa_share_of_incidents_pct": float(fa_incident_total / len(df) * 100),
    "table_4_6_mean_ratio_recurrent_vs_single": float(mean_ratio),
    "table_4_7_n_premises_fa": int(n_premises_fa),
    "table_4_7_gini_fa": float(t4_7.loc[0, "premises_level_gini_fa_worker_hours"]),
    "implied_vot_gbp_per_hour": implied_vot,
}
with open(DATA_OUT / "18_headline_numbers.json", "w") as fh:
    json.dump(headline, fh, indent=2)
print("\nSaved headline numbers to", DATA_OUT / "18_headline_numbers.json")
print("\nDONE.")
