# Pharmacy Sales Analytics

An end-to-end data analytics project exploring pharmacy sales quantities across eight ATC therapeutic groups. It combines data quality checks, a dimensional data model, monthly KPIs, seasonality and weather analysis, baseline forecasting, and decision-ready Excel and PowerPoint deliverables.

> **Scope:** the source data contains sales quantities, not prices or revenue. The analysis is descriptive and educational; weather correlations and forecast baselines should not be interpreted as causal or production-grade results.

## Project at a glance

| | |
|---|---|
| Analysis period | January 2014 – October 2019 (coverage varies by source frequency) |
| Therapeutic groups | 8 ATC groups |
| Source frequencies | Hourly, daily, weekly, and monthly |
| Central long-format dataset | 424,080 rows |
| Monthly analysis | 560 observations (70 months × 8 groups) |
| Main tools | Python, pandas, NumPy, Matplotlib, seaborn, openpyxl |

The ATC groups cover musculoskeletal, nervous-system, and respiratory medicines. The monthly source contains data through October 2019; the daily and hourly sources end on October 8, 2019, and the weekly source ends on October 13, 2019.

## What the project does

1. **Checks and prepares source data** — inspects missing values, duplicates, negative quantities, date parsing and calendar continuity; compares daily totals with hourly aggregates.
2. **Builds an analytical model** — reshapes the four source tables into a central long-format dataset, then creates `DIM_DATE`, `DIM_GROUPE_ATC`, and `DIM_GRANULARITE` dimensions with a `FACT_VENTES` fact table.
3. **Calculates sales KPIs** — produces monthly and year-over-year changes, group totals and averages, extrema, and group contribution/Pareto measures.
4. **Studies seasonality and weather context** — compares monthly patterns by ATC group and joins sales to complete monthly temperature observations. Correlation is exploratory, not causal.
5. **Evaluates simple forecast baselines** — compares a seasonal-naive forecast with a three-month moving average, including a September 2019 test and rolling backtesting from January 2018 to September 2019.
6. **Exports stakeholder deliverables** — writes processed CSV tables and an Excel decision-support workbook, and provides separate presentation decks for management, pharmacy buyers, and owners.

## Repository structure

```text
.
├── README.md
└── rush-2/
    ├── data/
    │   ├── Pharma_Ventes_Daily.csv
    │   ├── Pharma_Ventes_Hourly.csv
    │   ├── Pharma_Ventes_Weekly.csv
    │   ├── Pharma_Ventes_Monthly.csv
    │   ├── external/                 # Hourly weather observations and analysis
    │   └── processed/                # Central model, dimensions, KPIs
    ├── excel/
    │   └── Modele_Decisionnel_Pharma.xlsx
    ├── prevision/
    │   ├── analyse_prevision.py
    │   └── resultats/
    ├── présentation/
    │   ├── generer_tous_decks.py
    │   ├── 01_Deck_Manager.pptx
    │   ├── 02_Deck_Pharmacien_Acheteur.pptx
    │   └── 03_Deck_Owner.pptx
    ├── src/
    │   ├── analysis/                 # KPI and chart generation
    │   ├── dimensions/               # Star-schema dimensions
    │   ├── fact_table/               # Sales fact table
    │   └── main.py                   # Main data pipeline
    └── requirements.txt
```

## Getting started

Use Python 3 with `pip`. From the repository root, install the core dependencies:

```bash
python -m pip install -r rush-2/requirements.txt
```

Run the end-to-end pipeline:

```bash
python rush-2/src/main.py
```

The pipeline reads the source CSVs from `rush-2/data/` and generates processed tables under `rush-2/data/processed/` and the Excel workbook under `rush-2/excel/`.

### Optional tasks

Install the extra dependency needed for each task:

```bash
python -m pip install python-pptx  # Regenerate the presentation decks
python -m pip install statsmodels  # Run the forecasting script
```

Generate all three decks from the `rush-2` directory:

```bash
python présentation/generer_tous_decks.py
```

From inside `rush-2`, run the forecasting analysis so its `resultats/` output is placed beside the script:

```bash
cd prevision
python analyse_prevision.py
```

The optional Excel recalculation step in the main pipeline uses `xlwings` and requires Microsoft Excel; it is not needed for the core data processing.

## Outputs

- **Processed tables:** `rush-2/data/processed/` — central sales data, dimensions, fact table, monthly analysis, and group KPIs.
- **Excel workbook:** [Modele_Decisionnel_Pharma.xlsx](rush-2/excel/Modele_Decisionnel_Pharma.xlsx) — consolidated analytical tables and charts.
- **Presentation decks:** [Manager](rush-2/présentation/01_Deck_Manager.pptx), [Pharmacien / Acheteur](rush-2/présentation/02_Deck_Pharmacien_Acheteur.pptx), and [Owner](rush-2/présentation/03_Deck_Owner.pptx).
- **Forecast results:** `rush-2/prevision/resultats/analyse_mensuelle.csv`, along with forecast and backtest summaries printed by the script.

## Data and interpretation

The source files and processed extracts are included in this repository. Totals from different source frequencies should not be compared directly because their aggregation and period coverage differ. Forecasts are straightforward reference baselines, not a deployed forecasting service. Check the original dataset terms and attribution requirements before reusing the data.