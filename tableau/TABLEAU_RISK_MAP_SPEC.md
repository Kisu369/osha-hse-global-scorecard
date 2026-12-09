# Tableau Global Risk Map & Compliance Scorecard Specification

This specification documents how the standardized flat extracts in `data/tableau/` power the **OSHA & HSE Global Scorecard & Risk Map** in Tableau Desktop / Tableau Server.

## 1. Data Sources & Relationships (`data/tableau/`)

| Extract File | Granularity | Join / Relationship Key | Purpose |
| --- | --- | --- | --- |
| `site_risk_map.csv` | 1 row per site (56 sites) | `site_id` (Primary) | Geographic coordinates (`latitude`, `longitude`), site compliance score, risk tier, CAPA backlog |
| `monthly_compliance_trends.csv` | 1 row per site-month (672 rows) | `site_id` + `period_month` | Monthly OSHA 200k & ISO 45001 1M incident rates, training %, and reporting lag breakdown |
| `audit_lag_benchmark.csv` | 1 row per month (12 rows) | `period_month` | Global pre-automation vs. post-automation lag & SLA trend benchmark |
| `regional_crosswalk.csv` | 1 row per region (4 rows) | `region` | Metadata reference showing regional denominator & date normalization rules |

---

## 2. Tableau Calculated Fields

### Standardized Rate Toggle (Parameter-Driven: `p_Rate_Standard` = `"OSHA 200k"` | `"ISO 1M"`)

```tableau
// Selected Incident Rate (TRIR / TRIFR)
CASE [p_Rate_Standard]
    WHEN "OSHA 200k" THEN ([total_recordable_cases] * 200000) / SUM([exposure_hours])
    WHEN "ISO 1M"    THEN ([total_recordable_cases] * 1000000) / SUM([exposure_hours])
END
```

### Reporting Lag Reduction % (Before vs. After VBA Automation)

```tableau
// Legacy_Manual Mean Lag
{FIXED [region] : AVG(IF [automation_phase] = "Legacy_Manual" THEN [total_reporting_lag_days] END)}

// VBA_Automated Mean Lag
{FIXED [region] : AVG(IF [automation_phase] = "VBA_Automated" THEN [total_reporting_lag_days] END)}

// Lag Reduction %
([Legacy_Manual Mean Lag] - [VBA_Automated Mean Lag]) / [Legacy_Manual Mean Lag]
```

### Risk Tier Classification (Diverging Color Encoded)

```tableau
IF [compliance_score] < 55 OR [critical_open_capas] >= 2 THEN "Critical"
ELSEIF [compliance_score] < 70 OR [critical_open_capas] = 1 THEN "High"
ELSEIF [compliance_score] < 85 THEN "Moderate"
ELSE "Low"
END
```

---

## 3. Global Risk Map Visual Encoding

- **Marks:** Dual-Axis Map (`Longitude` on Columns, `Latitude` on Rows)
  - **Layer 1 (Country Context):** Filled Map on `iso3` using light slate background (`#E2E8F0`) with region borders.
  - **Layer 2 (Facility Risk Hotspots):** Circle Marks on `site_id`:
    - **Color (`risk_tier`):** `Critical` `#DC2626`, `High` `#EA580C`, `Moderate` `#D97706`, `Low` `#16A34A`
    - **Size:** `headcount` (scaled 260–780 FTE)
    - **Tooltip:** Site Name, City/Country, Regulatory Framework, Standardized TRIR (200k) & TRIFR (1M), Compliance Score (`/100`), Open Overdue CAPAs, and Lag Reduction %.

---

## 4. Local Interactive Equivalent

For environments without Tableau Desktop installed, `src/build_dashboard.py` generates a standalone interactive HTML/SVG equivalent in [`dashboard/index.html`](../dashboard/index.html) backed by the exact same `data/processed/scorecard_snapshot.json` dataset.
