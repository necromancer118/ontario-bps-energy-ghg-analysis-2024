# Ontario BPS Energy Use and GHG Emissions Analysis (2024)

[![Open the live Streamlit dashboard](https://static.streamlit.io/badges/streamlit_badge_black_white.svg)](https://ontario-bps-energy-ghg-analysis-2024-td8fwyqrqmdgiuvbu4snhu.streamlit.app/)

**Live demo:** [Ontario BPS Energy & Grid Explorer](https://ontario-bps-energy-ghg-analysis-2024-td8fwyqrqmdgiuvbu4snhu.streamlit.app/)

An end-to-end data-quality and portfolio analysis of Ontario's 2024 Broader Public Sector (BPS) energy-use and greenhouse-gas emissions data. Development began in Visual Studio Code with Python and Jupyter Notebook, then gradually evolved into a reproducible Python program that generates the final Excel dashboard. A Streamlit companion adds selected Ontario electricity-system comparisons through June 2026 without changing the BPS reporting-year scope.

The project converts 11,857 facility-level records into a quality-adjusted, management-ready Excel dashboard with KPI cards, sector and property-type comparisons, energy-mix analysis, facility prioritization, and documented validation checks.

## Interactive Streamlit Dashboard

The repository also includes a lightweight interactive dashboard that keeps the BPS disclosure analysis fixed to 2024 while adding a deliberately small set of useful Ontario electricity-system comparisons:

- BPS portfolio KPIs, sector shares, site-energy mix, facility benchmarking, and CSV export.
- Sector-faceted energy-intensity and emissions views, reducing bubble overlap while preserving responsive filtering, zoom, and hover detail.
- Monthly Ontario demand, generator output by fuel type, non-emitting generation share, peak demand, and market-price context for 2024, 2025, and the completed January-June 2026 period.
- Full source-year views for 2024 and 2025, plus matched January-June comparisons across all three years so the partial 2026 period is not compared with a full year.
- An explicit market-design boundary: legacy HOEP ends on April 30, 2025, and OEMP begins on May 1, 2025. The dashboard does not treat them as one unchanged price series.
- A restrained, professional low-carbon visual system with clearer chart hierarchy, accessible contrast, subtle motion, and cached local data for smooth interaction.
- Static, source-linked snapshots only. The deployed application makes no runtime requests to IESO and is not a real-time monitoring service.

Run it locally from the repository root:

```bash
pip install -r requirements.txt
streamlit run app.py
```

The compact files under `data/processed/` are prepared in advance. `data_manifest.json` records coverage, source URLs, SHA-256 hashes, the common complete-month cutoff, and the HOEP-to-OEMP comparability rule. Most inputs are versioned IESO reports; the maintained OEMP page is captured with a timestamp and content hash.

## Project Highlights

- Built a 13-sheet Excel dashboard with 10 native charts, filterable Excel tables, and automated validation.
- Recalculated Energy Use Intensity (EUI) and GHG intensity using a consistent self-reported gross floor area (GFA) denominator.
- Separated high absolute emissions (scale impact) from high peer-relative EUI (efficiency opportunity).
- Implemented rule-based data-quality checks for invalid floor area, missing measures, unit conversions, inconsistent reported intensities, energy-component reconciliation, and potential duplicates.
- Preserved raw reported values while creating a quality-adjusted view for decision-making.
- Added an automated validation sheet with 10 reconciliation and completeness checks.

## Key Findings

| Metric | Quality-adjusted result |
|---|---:|
| Reported facilities | 11,857 |
| Facilities included in adjusted totals | 11,856 |
| Site energy | 59.88 million GJ |
| GHG emissions | 1.89 million tCO2e |
| Valid positive self-reported GFA | 43.97 million m² |
| Median recalculated EUI | 23.54 ekWh/sqft |
| Median recalculated GHG intensity | 28.03 kgCO2e/m² |
| GHG contribution from the top 5% of facilities | 79.0% |

One Algonquin College record reported approximately 10.53 billion GJ of site energy and 737.23 million tCO2e. This single record represented about 99.4% of raw site energy and 99.7% of raw GHG emissions. The source value is retained for auditability but quarantined from the adjusted dashboard and summary calculations pending source-system verification.

Additional data-quality findings include:

- 355 records with missing or non-positive self-reported GFA.
- 1,436 records with self-reported GFA greater than 0 but below 10 m².
- 1,194 records where reported EUI differs from the recalculated value by more than 5%.
- 1,123 records where reported GHG intensity differs from the recalculated value by more than 5%.

## Dashboard Contents

The final English workbook is available here. The workbook stored in this repository is regenerated from the current `build_excel_dashboard.py`, so the published result and the Python code represent the same project version:

[`BPS_2024_Energy_GHG_Dashboard_English.xlsx`](excel_outputs/BPS_2024_Energy_GHG_Dashboard_English.xlsx)

| Worksheet | Purpose |
|---|---|
| Instructions | Reading order, metric scope, and limitations |
| Executive Dashboard | KPI cards, raw-vs-adjusted comparison, sector analysis, and energy mix |
| Analysis Review | Assessment of the original analytical approach and improvements |
| Sector Summary | Energy, emissions, floor area, intensity, and coverage by sector |
| Property Types | Property-type impact and efficiency comparisons |
| Organizations | Organization-level portfolio summary |
| Cities | City-level portfolio summary |
| Energy Mix | Electricity, natural gas, district energy, other fuels, and unallocated differences |
| Priority Facilities | High-emitting and high peer-relative EUI facilities |
| Data Quality | Quality-rule counts, critical anomaly, and records requiring review |
| Clean Data | Facility-level analytical dataset with recalculated metrics and flags |
| Data Dictionary | Definitions, units, calculations, and recommended use |
| Validation | Automated reconciliation and completeness checks |

## Project Evolution

This project was developed incrementally rather than created as a finished dashboard in one step.

1. **Initial exploration in Visual Studio Code, Jupyter Notebook, and Python**

   [`notebooks/Experiment1.ipynb`](notebooks/Experiment1.ipynb) is the original exploratory work. It is preserved unchanged and documents the starting point: importing the Ontario dataset, inspecting columns and missing values, testing early cleaning ideas, comparing sector EUI, creating preliminary charts, and preparing early BI exports.

2. **Transition from exploration to a reproducible Python workflow**

   The later Excel programming was built on that notebook work. The same dataset, analytical questions, and lessons from the exploratory phase were carried forward into [`build_excel_dashboard.py`](build_excel_dashboard.py). Notebook experiments were gradually consolidated into named functions, repeatable calculations, documented quality rules, validation checks, and automated workbook generation.

3. **Data-quality and analytical refinement**

   Further investigation identified the catastrophic Algonquin College record, invalid or extremely small floor-area values, and inconsistencies in reported intensity fields. The final Python workflow therefore preserves the raw source values, quarantines only the critical anomaly for sensitivity analysis, recalculates EUI and GHG intensity with a consistent GFA denominator, and uses more robust portfolio summaries.

4. **Final Excel dashboard and English presentation**

   The Python generator was extended to produce the complete 13-sheet Excel deliverable, including KPI cards, tables, charts, data-quality details, and automated validation. The final presentation refinements were then encoded back into Python, so the current English workbook is recreated directly from the source data through the same reproducible workflow.

The notebook shows how the analysis began and how the author's Python skills developed over time. The generator is the authoritative source for the final calculations and published Excel dashboard.

## Methodology

### Quality-adjusted totals

Raw reported values are never overwritten. A record is temporarily quarantined from adjusted totals when it exceeds a conservative catastrophic-anomaly threshold:

- Site Energy > 100,000,000 GJ, or
- GHG Emissions > 1,000,000 tCO2e.

### Recalculated intensity metrics

```text
Recalculated EUI (ekWh/sqft)
= Site Energy (GJ) / Self-Reported GFA (m²) × 25.8064

Recalculated GHG Intensity (kgCO2e/m²)
= GHG Emissions (tCO2e) × 1,000 / Self-Reported GFA (m²)
```

Intensity benchmarking includes records with self-reported GFA of at least 10 m² and a valid numerator. Portfolio summaries emphasize medians and weighted values because simple averages are highly sensitive to invalid or extremely small floor-area values.

### Prioritization logic

- **High emissions impact:** identifies facilities with the largest absolute GHG contribution.
- **High peer-relative EUI:** identifies facilities in the top 10% of recalculated EUI within their property type when the peer group contains at least 10 valid records.
- **Data-quality review:** identifies records requiring verification independently of operational performance.

## Technology

- Python
- pandas and NumPy
- Streamlit and Plotly
- matplotlib
- openpyxl
- Jupyter Notebook in Visual Studio Code
- Microsoft Excel
- Power BI (early exploratory output)

## Repository Structure

```text
.
├── .streamlit/
│   └── config.toml
├── app.py
├── dashboard/
│   ├── __init__.py
│   ├── charts.py
│   └── data.py
├── assets/
│   └── dashboard.css
├── data/processed/
│   ├── bps_facilities_2024.csv.gz
│   ├── ieso_demand_monthly_2024_2026.csv.gz
│   ├── ieso_generation_monthly_2024_2026.csv.gz
│   ├── ieso_generation_monthly_2024.csv.gz
│   ├── ieso_hourly_2024.csv.gz
│   ├── ieso_matched_h1_summary_2024_2026.csv.gz
│   ├── ieso_price_monthly_2024_2026.csv.gz
│   └── data_manifest.json
├── README.md
├── requirements.txt
├── build_excel_dashboard.py
├── scripts/
│   └── prepare_dashboard_data.py
├── tests/
│   ├── test_app_smoke.py
│   ├── test_charts.py
│   ├── test_data_contracts.py
│   └── test_ieso_multiyear.py
├── notebooks/
│   └── Experiment1.ipynb
└── excel_outputs/
    └── BPS_2024_Energy_GHG_Dashboard_English.xlsx
```

The public repository intentionally excludes downloaded raw data, intermediate workbooks, caches, and Power BI working files. The official source workbook can be downloaded directly from the Ontario Data Catalogue.

## Reproduce the Analysis

1. Clone the repository and create a virtual environment.

   ```bash
   python -m venv .venv
   .venv\Scripts\activate
   pip install -r requirements.txt
   ```

2. Download the official [2024 BPS dataset](https://data.ontario.ca/en/dataset/energy-use-and-greenhouse-gas-emissions-for-the-broader-public-sector/resource/b6b569cf-5d3a-4b96-9972-ea428c316278) and save it in the project root as `Data1.xlsx`.

3. Generate and validate the dashboard.

   ```bash
   python build_excel_dashboard.py
   ```

   The generator defines worksheet names, table headers, chart titles, notes, and validation messages directly in English from the source data.

4. Open `excel_outputs/BPS_2024_Energy_GHG_Dashboard_English.xlsx`.

The generator incorporates the final presentation layout directly in code, so running it recreates the complete English workbook from the source data with the final presentation layout defined in code.

### Refresh the dashboard snapshots

The committed BPS snapshot remains fixed to reporting year 2024. The IESO inputs contain the full 2024 and 2025 source years and are capped at June 30 for 2026, the latest month complete across the selected demand, monthly generation, and price indicators. Cross-year comparisons that include 2026 use matched January-June periods.

To rebuild the compact snapshots manually, run:

```bash
python scripts/prepare_dashboard_data.py
```

This explicit offline preparation step reads the published Excel workbook; downloads the selected 2024-2026 IESO demand, generation, HOEP, and OEMP sources; validates dates, expected fuel categories, coverage, and price regimes; and writes the compact gzip CSVs plus `data_manifest.json`. Raw observations after the common complete-month cutoff are deliberately excluded. The Streamlit application never runs this refresh step and never calls IESO at runtime.

### Deploy on Streamlit Community Cloud

1. Push these files to the repository's default branch.
2. In Streamlit Community Cloud, choose this GitHub repository and set the entry point to `app.py`.
3. Select Python 3.12 and deploy. No secrets are required.

The application reads only repository files at runtime, so a temporary IESO outage does not affect visitors.

## Data Source and Licence

The source data is published by the Government of Ontario in the [Ontario Data Catalogue](https://data.ontario.ca/en/dataset/energy-use-and-greenhouse-gas-emissions-for-the-broader-public-sector). The 2024 resource covers January 1 to December 31, 2024 and is provided under the [Open Government Licence – Ontario](https://www.ontario.ca/page/open-government-licence-ontario).

Ontario grid context comes from IESO public reports and its official market-price page:

- Hourly Demand reports for [2024](https://reports-public.ieso.ca/public/Demand/PUB_Demand_2024_v395.csv), [2025](https://reports-public.ieso.ca/public/Demand/PUB_Demand_2025_v396.csv), and [2026](https://reports-public.ieso.ca/public/Demand/PUB_Demand_2026_v238.csv).
- Monthly Generator Output by Fuel Type reports for [2024](https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/PUB_GenOutputbyFuelMonthly_2024_v16.xml), [2025](https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/PUB_GenOutputbyFuelMonthly_2025_v14.xml), and [2026](https://reports-public.ieso.ca/public/GenOutputbyFuelMonthly/PUB_GenOutputbyFuelMonthly_2026_v6.xml). The detailed 2024 hourly profile uses the versioned [Hourly Generator Output by Fuel Type](https://reports-public.ieso.ca/public/GenOutputbyFuelHourly/PUB_GenOutputbyFuelHourly_2024_v364.xml) report.
- Legacy HOEP reports for [2024](https://reports-public.ieso.ca/public/PriceHOEPPredispOR/PUB_PriceHOEPPredispOR_2024_v395.csv) and [2025](https://reports-public.ieso.ca/public/PriceHOEPPredispOR/PUB_PriceHOEPPredispOR_2025_v119.csv), used only through April 30, 2025.
- IESO's [Ontario Market Prices](https://www.ieso.ca/power-data/Price-Overview/Ontario-Market-Prices) page for weighted monthly OEMP from May 1, 2025 onward. Unlike the annual reports, this page is maintained rather than version-pinned, so the manifest records the captured bytes and timestamp.

The monthly comparison files cover all months in 2024 and 2025 and January-June 2026. The matched-period summary compares January-June in each year. Price values are labelled by regime and should be compared only within legacy HOEP or renewed-market OEMP definitions.

This repository is an independent portfolio project and is not an official Government of Ontario analysis. Missing or incorrect source data remains the responsibility of the reporting BPS organization, as stated by the dataset publisher.

## Limitations

- The BPS dataset contains only 2024 observations, so the facility portfolio does not support BPS year-over-year trend analysis. The 2024-2026 comparisons apply only to selected IESO system indicators.
- Quarantining the critical record is a sensitivity treatment, not a correction to the source data.
- High absolute emissions may reflect facility scale and should not automatically be interpreted as inefficiency.
- Peer benchmarks depend on self-reported property type and floor area.
- BPS disclosures are annual and cannot be linked to hourly IESO demand, generation, or price observations at facility level.
- When 2026 is included, like-for-like comparisons use January-June only. Full-year values are available only for 2024 and 2025; the snapshot is intentionally not real time.
- HOEP and OEMP belong to different Ontario market designs. The May 1, 2025 boundary is explicit, and changes across it should not be interpreted as a continuous like-for-like price trend.
- The official 2025 Hourly Demand archive omits HE1 on May 1. The missing hour is not imputed; coverage fields expose the resulting 743 of 744 observed May hours.
- The OEMP source is a maintained web page rather than an immutable annual archive. Reproducibility therefore depends on the capture timestamp and SHA-256 hash stored in the manifest.
- The IESO monthly fuel report excludes embedded generation; the hourly profile has a narrower registered-generator reporting scope.
- Ontario demand and reported generation should not be treated as a direct supply-demand balance because imports, exports, losses, embedded generation, and coverage differ.
