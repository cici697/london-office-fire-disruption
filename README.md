# Where Office Fire Disruption Concentrates in London

**MSc Urban Spatial Science dissertation (UCL CASA, 2026) · Supervisor: Dr Huanfa Chen**

![Spatial distribution of office worker-hour burden by LSOA and Lorenz curve of incident-level burden](figures/main_figure.png)

Fire alarms and fire service attendance interrupt work even when there is no fire. This project estimates that hidden cost for office buildings in Greater London and asks **how concentrated it is**: across individual incidents, across repeat premises, and across small areas.

## Key findings

- About **10,700 office incidents** attended by the London Fire Brigade (2021–2023) were linked to mobilisation times and building floor-area estimates.
- The **top 10% of incidents produced 60.35%** of estimated worker-hours lost (incident-level Gini = 0.72); the top 1% (108 incidents) produced 28.96%.
- The **top 10% of premises (617 buildings) produced 66.14%** of the burden (premises-level Gini = 0.77), so prevention can focus on a small, identifiable set of sites.
- Translated into wage costs, the burden ranges from **£6.5m to £16.2m** over three years depending on the working-hours assumption; concentration measures barely move (Gini 0.71–0.73).

## Method

1. **Disruption duration proxy** – pre-notification allowance + call handling + incident-specific mobilisation-to-departure time.
2. **Affected workers proxy** – office floor area matched to each incident location (spatial matching in DuckDB / GeoPandas) × worker-density assumptions.
3. **Worker-hour burden** – workers × duration per incident, then monetary translation.
4. **Concentration analysis** – Lorenz curves, Gini coefficients, top 1/5/10% shares at incident and premises level; false-alarm decomposition.
5. **Spatial accumulation** – LSOA choropleths (quantile and log scales) and borough summaries.
6. **Sensitivity** – working-hour windows, density and duration assumptions.

## Repository structure

```
notebooks/   numbered analysis notebooks (01–19b); *_builder.py scripts regenerate the notebooks
figures/     main figure and key result figures
data/        how to obtain the input data (raw data are not included)
```

The analysis runs in order of the notebook numbers. The final baseline is `12c_technically_corrected_office_baseline`; results, concentration and maps are in notebooks 13–19b.

## How to run

```bash
pip install -r requirements.txt
```

Download the data listed in `data/README.md` into `data_raw/`. Several notebooks use an absolute project path (`F:\dissertation_fire_disruption`); change the project path near the top of each notebook to your own folder.

## Tools

Python · pandas · GeoPandas · DuckDB · matplotlib · contextily · openpyxl

## Author

Qian Guo · MSc Urban Spatial Science, UCL · [LinkedIn](https://www.linkedin.com/in/qian-guo-6816813a3/) · [Guoqian02141@outlook.com](mailto:Guoqian02141@outlook.com)
