# Multi-Region Regulatory Compliance & Audit Tracker (OSHA & HSE Global Scorecard)

An end-to-end compliance analytics, Excel/VBA automation, and BI risk-mapping system covering **56 global facilities across 26 countries and 4 regulatory regions** (`NA`, `EMEA`, `APAC`, `LATAM`).

## Key Capabilities

1. **Multi-Region Regulatory Standardization (`src/schema.py`, `src/etl_standardize.py`)**
   - Harmonizes heterogeneous regional safety feeds:
     - **North America (`NA`):** US OSHA 29 CFR 1904 / CCOHS (`200,000` exposure-hour denominator, `MM/DD/YYYY`, DAFW/DJTR taxonomy)
     - **EMEA:** EU-OSHA / UK HSE RIDDOR / ISO 45001 (`1,000,000` exposure-hour denominator, `DD/MM/YYYY`, pre-computed LTIFR/TRIFR)
     - **APAC:** SG MOM WSH / JISHA / SafeWork AU / DISH IN (`1,000,000` base, `YYYY/MM/DD`, FTE × shift-hour calculation)
     - **LATAM:** STPS NOM / Brazil NR / SUSESO (`200k` & `1M` mixed country denominators, `DD-MM-YYYY`, Spanish/Portuguese labels)
   - Normalizes all metrics to **both** **OSHA 200,000-hour** (`TRIR`, `LTIR`, `DART`, `Severity Rate`) and **ISO 45001 1,000,000-hour** (`TRIFR`, `LTIFR`) bases with zero calculation discrepancies.

2. **Automated Excel Workbook & Modular VBA Engine (`output/OSHA_HSE_Global_Audit_Tracker.xlsx`, `vba/`)**
   - 6 structured worksheets (`Executive_Scorecard`, `Site_Scorecard`, `Monthly_Incident_Log`, `Audit_CAPA_Tracker`, `Standardization_Crosswalk`, `Lists_Config`) powered by live native Excel formulas (`SUMIFS`, `AVERAGEIFS`, `COUNTIFS`, `IF`), conditional RAG formatting, dropdown validations, and native charts.
   - Modular Mac+Windows-compatible VBA suite (`mod_Config.bas`, `mod_AuditIngestion.bas`, `mod_ScorecardEngine.bas`, `mod_TableauExport.bas`, `mod_AutomatedAlerts.bas`) automating CSV ingestion, deduplication, unit conversion, and weekly escalation digests.

3. **Compliance Reporting Lag Reduction (~76.6% Improvement)**
   - Compares 6 months of `Legacy_Manual` consolidation (`12.65` mean calendar days post month-end) against 6 months of `VBA_Automated` ingestion & BI export (`2.96` mean calendar days), delivering a **76.6% reduction in compliance reporting lag**.

4. **Interactive BI Scorecard & Tableau Risk Map (`dashboard/`, `tableau/`)**
   - Standalone interactive HTML/SVG Global BI Scorecard (`dashboard/index.html`) with live OSHA 200k ↔ ISO 1M toggle, region & risk-tier filtering, zoomable world facility risk map, facility CAPA drilldown drawer, reporting-lag reduction chart, and regulatory crosswalk viewer.
   - Normalized flat extracts in `data/tableau/` plus full Tableau calculated field & dual-axis map specs in [`tableau/TABLEAU_RISK_MAP_SPEC.md`](tableau/TABLEAU_RISK_MAP_SPEC.md).

## Project Structure

```text
osha-hse-global-scorecard/
├── run_pipeline.py                 # One-command ETL + Excel + Dashboard generator
├── src/
│   ├── schema.py                   # 56-site registry, OSHA/ISO rate formulas, 4-pillar scoring
│   ├── generate_data.py            # Seeded heterogeneous regional CSV & CAPA generator
│   ├── etl_standardize.py          # Ingestion, crosswalk normalization, SQLite + CSV + JSON exports
│   ├── build_excel_tracker.py      # Formatted multi-tab .xlsx generator with live Excel formulas
│   └── build_dashboard.py          # Interactive BI Scorecard & SVG World Risk Map builder
├── vba/
│   ├── mod_Config.bas              # Constants and rate helper functions
│   ├── mod_AuditIngestion.bas      # Cross-platform Mac/Win CSV parser & normalizer
│   ├── mod_ScorecardEngine.bas     # Automated RAG & hotspot sorting engine
│   ├── mod_TableauExport.bas       # Denormalized Tableau CSV exporter
│   ├── mod_AutomatedAlerts.bas     # HTML weekly escalation digest generator
│   ├── ThisWorkbook.cls            # Workbook open auto-refresh hook
│   └── README_VBA_IMPORT.md        # Import instructions for .xlsm
├── tableau/
│   └── TABLEAU_RISK_MAP_SPEC.md    # Tableau Desktop/Server data model & LOD formulas
├── dashboard/                      # Interactive BI web scorecard (index.html, styles.css, app.js, data.js)
├── data/
│   ├── raw/                        # Heterogeneous regional source CSVs & audit logs
│   ├── processed/                  # Unified CSVs, SQLite DB (compliance.db), JSON snapshot
│   └── tableau/                    # Tableau-ready flat extracts
├── output/
│   └── OSHA_HSE_Global_Audit_Tracker.xlsx
└── tests/
    └── test_pipeline.py            # Unit & end-to-end verification tests (unittest)
```

## Quick Start

```bash
pip install -r requirements.txt
python3 run_pipeline.py
python3 -m unittest discover -s tests -v
```

Open [`dashboard/index.html`](dashboard/index.html) in any browser (or serve via `python3 -m http.server 8000 --directory dashboard`), and open [`output/OSHA_HSE_Global_Audit_Tracker.xlsx`](output/OSHA_HSE_Global_Audit_Tracker.xlsx) in Microsoft Excel.
