# Ontario BPS Energy Use and GHG Emissions Analysis (2024)

An end-to-end data-quality and portfolio analysis of Ontario's 2024 Broader Public Sector (BPS) energy-use and greenhouse-gas emissions data. Development began in Visual Studio Code with Python and Jupyter Notebook, then gradually evolved into a reproducible Python program that generates the final Excel dashboard.

The project converts 11,857 facility-level records into a quality-adjusted, management-ready Excel dashboard with KPI cards, sector and property-type comparisons, energy-mix analysis, facility prioritization, and documented validation checks.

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
- matplotlib
- openpyxl
- Jupyter Notebook in Visual Studio Code
- Microsoft Excel
- Power BI (early exploratory output)

## Repository Structure

```text
.
├── README.md
├── requirements.txt
├── build_excel_dashboard.py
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

## Data Source and Licence

The source data is published by the Government of Ontario in the [Ontario Data Catalogue](https://data.ontario.ca/en/dataset/energy-use-and-greenhouse-gas-emissions-for-the-broader-public-sector). The 2024 resource covers January 1 to December 31, 2024 and is provided under the [Open Government Licence – Ontario](https://www.ontario.ca/page/open-government-licence-ontario).

This repository is an independent portfolio project and is not an official Government of Ontario analysis. Missing or incorrect source data remains the responsibility of the reporting BPS organization, as stated by the dataset publisher.

## Limitations

- The dataset contains only 2024 observations, so it does not support year-over-year trend analysis.
- Quarantining the critical record is a sensitivity treatment, not a correction to the source data.
- High absolute emissions may reflect facility scale and should not automatically be interpreted as inefficiency.
- Peer benchmarks depend on self-reported property type and floor area.
