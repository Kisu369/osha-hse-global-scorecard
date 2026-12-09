"""Build the Multi-Region OSHA & HSE Global Audit Tracker Excel Workbook (.xlsx).

Produces output/OSHA_HSE_Global_Audit_Tracker.xlsx with 6 structured tabs,
live native Excel formulas (SUMIFS/COUNTIFS/AVERAGEIFS/IF), conditional
formatting, data validation dropdowns, freeze panes, and native Excel charts.
"""

from __future__ import annotations

import csv
import datetime as dt
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
from openpyxl.chart import BarChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

from src.schema import (
    BENCHMARK_DART,
    BENCHMARK_TRIR,
    REGIONAL_CROSSWALK,
    SLA_TARGET_LAG_DAYS,
)


PROJECT_ROOT = Path(__file__).resolve().parent.parent
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"
RAW_DIR = PROJECT_ROOT / "data" / "raw"
OUTPUT_DIR = PROJECT_ROOT / "output"
WORKBOOK_PATH = OUTPUT_DIR / "OSHA_HSE_Global_Audit_Tracker.xlsx"

# Theme colors (Corporate Navy + Slate + RAG status)
NAVY = "0F2744"
BLUE_ACCENT = "1D4ED8"
SLATE_BG = "F1F5F9"
HEADER_BG = "1E3A5F"
BORDER_GRAY = "CBD5E1"
WHITE = "FFFFFF"

RED_FILL = PatternFill("solid", fgColor="FEE2E2")
RED_FONT = Font(name="Calibri", size=10, bold=True, color="991B1B")
AMBER_FILL = PatternFill("solid", fgColor="FFEDD5")
AMBER_FONT = Font(name="Calibri", size=10, bold=True, color="9A3412")
YELLOW_FILL = PatternFill("solid", fgColor="FEF9C3")
YELLOW_FONT = Font(name="Calibri", size=10, bold=True, color="854D0E")
GREEN_FILL = PatternFill("solid", fgColor="DCFCE7")
GREEN_FONT = Font(name="Calibri", size=10, bold=True, color="166534")

THIN_BORDER = Border(
    left=Side(style="thin", color=BORDER_GRAY),
    right=Side(style="thin", color=BORDER_GRAY),
    top=Side(style="thin", color=BORDER_GRAY),
    bottom=Side(style="thin", color=BORDER_GRAY),
)

HEADER_FILL = PatternFill("solid", fgColor=HEADER_BG)
HEADER_FONT = Font(name="Calibri", size=10, bold=True, color=WHITE)
SUBHEADER_FILL = PatternFill("solid", fgColor="E2E8F0")
TITLE_FILL = PatternFill("solid", fgColor=NAVY)
TITLE_FONT = Font(name="Calibri", size=15, bold=True, color=WHITE)
SUBTITLE_FONT = Font(name="Calibri", size=10, italic=True, color="E2E8F0")
BODY_FONT = Font(name="Calibri", size=10, color="0F172A")
BOLD_FONT = Font(name="Calibri", size=10, bold=True, color="0F172A")
KPI_LABEL_FONT = Font(name="Calibri", size=9, bold=True, color="475569")
KPI_VAL_FONT = Font(name="Calibri", size=18, bold=True, color=NAVY)


def _load_csv(path: Path) -> List[Dict[str, str]]:
    with path.open("r", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def _style_banner(ws, max_col: int, title: str, subtitle: str) -> None:
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=max_col)
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=max_col)
    c1 = ws.cell(row=1, column=1, value=title)
    c1.fill = TITLE_FILL
    c1.font = TITLE_FONT
    c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    c2 = ws.cell(row=2, column=1, value=subtitle)
    c2.fill = TITLE_FILL
    c2.font = SUBTITLE_FONT
    c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[1].height = 28
    ws.row_dimensions[2].height = 18


def _style_table_headers(ws, row_idx: int, headers: List[str]) -> None:
    ws.row_dimensions[row_idx].height = 26
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=col_idx, value=h)
        cell.fill = HEADER_FILL
        cell.font = HEADER_FONT
        cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        cell.border = THIN_BORDER


def _auto_fit_columns(ws, min_width: int = 10, max_width: int = 42) -> None:
    for col in ws.columns:
        col_letter = get_column_letter(col[0].column)
        longest = 0
        for cell in col:
            if cell.row <= 2:
                continue
            val = "" if cell.value is None else str(cell.value)
            if val.startswith("="):
                continue
            longest = max(longest, len(val))
        ws.column_dimensions[col_letter].width = max(min_width, min(max_width, longest + 4))


def _build_lists_config(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Lists_Config")
    _style_banner(
        ws,
        5,
        "Configuration, Benchmarks & Validation Lists",
        "Centralized thresholds referenced by Executive_Scorecard, Site_Scorecard, and Audit_CAPA_Tracker formulas",
    )

    ws["A4"] = "Parameter"
    ws["B4"] = "Value"
    ws["C4"] = "Description"
    _style_table_headers(ws, 4, ["Parameter", "Value", "Description"])

    params = [
        ("OSHA_BASE_HOURS", 200000, "US OSHA 29 CFR 1904 exposure hours denominator"),
        ("ISO_BASE_HOURS", 1000000, "ISO 45001 / EU-OSHA / APAC exposure hours denominator"),
        ("SLA_TARGET_LAG_DAYS", SLA_TARGET_LAG_DAYS, "Target monthly reporting turnaround SLA (calendar days)"),
        ("BENCHMARK_TRIR", BENCHMARK_TRIR, "Corporate target TRIR (per 200,000 hours)"),
        ("BENCHMARK_DART", BENCHMARK_DART, "Corporate target DART rate (per 200,000 hours)"),
    ]
    for idx, (k, v, desc) in enumerate(params, start=5):
        ws.cell(row=idx, column=1, value=k).font = BOLD_FONT
        ws.cell(row=idx, column=2, value=v).font = BODY_FONT
        ws.cell(row=idx, column=3, value=desc).font = BODY_FONT
        for c in range(1, 4):
            ws.cell(row=idx, column=c).border = THIN_BORDER

    # Dropdown lookup lists in columns E..G
    ws["E4"] = "Regions"
    ws["F4"] = "Audit_Severities"
    ws["G4"] = "CAPA_Statuses"
    for col_idx, h in [(5, "Regions"), (6, "Audit_Severities"), (7, "CAPA_Statuses")]:
        c = ws.cell(row=4, column=col_idx, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.border = THIN_BORDER

    for i, r in enumerate(["NA", "EMEA", "APAC", "LATAM"], start=5):
        ws.cell(row=i, column=5, value=r).border = THIN_BORDER
    for i, s in enumerate(["Critical", "Major", "Minor"], start=5):
        ws.cell(row=i, column=6, value=s).border = THIN_BORDER
    for i, st in enumerate(["Closed On-Time", "Closed Late", "Open - In Progress", "Open - Overdue"], start=5):
        ws.cell(row=i, column=7, value=st).border = THIN_BORDER

    _auto_fit_columns(ws)


def _build_crosswalk_sheet(wb: openpyxl.Workbook) -> None:
    ws = wb.create_sheet("Standardization_Crosswalk")
    headers = [
        "Region", "Regulatory Framework", "Native Denominator", "Native Date Format",
        "Native LTI Definition", "Native Restricted Definition", "Native Other Recordable",
        "Factor to OSHA 200k", "Factor to ISO 1M", "Harmonization Rule",
    ]
    _style_banner(
        ws,
        len(headers),
        "Multi-Region Regulatory Metric Standardization Crosswalk",
        "Mapping heterogeneous NA, EMEA, APAC, and LATAM schemas into unified OSHA 200k and ISO 45001 1M KPIs",
    )
    _style_table_headers(ws, 4, headers)

    for idx, row in enumerate(REGIONAL_CROSSWALK, start=5):
        vals = [
            row["region"], row["framework"], row["native_denominator"], row["native_date_format"],
            row["native_lti_term"], row["native_restricted_term"], row["native_other_term"],
            row["conversion_to_osha_200k"], row["conversion_to_iso_1m"], row["global_standard_mapping"],
        ]
        ws.row_dimensions[idx].height = 32
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = BOLD_FONT if col_idx == 1 else BODY_FONT
            c.alignment = Alignment(vertical="center", wrap_text=True, horizontal="center" if col_idx in (1, 3, 4, 8, 9) else "left")
            c.border = THIN_BORDER
    ws.freeze_panes = "A5"
    _auto_fit_columns(ws, min_width=14, max_width=40)


def _build_monthly_log_sheet(wb: openpyxl.Workbook, monthly_rows: List[Dict[str, str]]) -> int:
    ws = wb.create_sheet("Monthly_Incident_Log")
    headers = [
        "Site ID", "Site Name", "Region", "Country", "Period Month",
        "Period End Date", "Submission Date", "Reconciliation Date", "Automation Phase",
        "Sub Lag (d)", "Rec Lag (d)", "Total Lag (d)", "SLA Met (<=5d)",
        "Exposure Hours", "LTI Cases", "Restricted Cases", "Other Recordable",
        "DART Cases", "Total Recordable", "Lost Workdays", "Near Misses",
        "Training %", "TRIR (200k)", "LTIR (200k)", "DART Rate (200k)",
        "TRIFR (1M)", "Source System", "Native Denom",
    ]
    _style_banner(
        ws,
        len(headers),
        "Standardized Monthly OSHA & HSE Incident & Reporting Lag Log",
        "672 normalized monthly submissions (56 sites x 12 months) with live formula lag tracking and dual 200k/1M rate calculation",
    )
    _style_table_headers(ws, 4, headers)

    start_row = 5
    for idx, row in enumerate(monthly_rows, start=start_row):
        period_dt = dt.date.fromisoformat(row["period_end_date"])
        sub_dt = dt.date.fromisoformat(row["submission_date"])
        rec_dt = dt.date.fromisoformat(row["reconciliation_date"])

        vals: List[Any] = [
            row["site_id"],
            row["site_name"],
            row["region"],
            row["country"],
            row["period_month"],
            period_dt,
            sub_dt,
            rec_dt,
            row["automation_phase"],
            f"=G{idx}-F{idx}",                       # Sub Lag (d)
            f"=H{idx}-G{idx}",                       # Rec Lag (d)
            f"=H{idx}-F{idx}",                       # Total Lag (d)
            f'=IF(L{idx}<=Lists_Config!$B$7,"Yes","No")',  # SLA Met
            float(row["exposure_hours"]),
            int(row["lti_cases"]),
            int(row["restricted_cases"]),
            int(row["other_recordable_cases"]),
            f"=O{idx}+P{idx}",                       # DART Cases
            f"=O{idx}+P{idx}+Q{idx}",                # Total Recordable
            int(row["lost_workdays"]),
            int(row["near_miss_count"]),
            float(row["training_completion_pct"]) / 100.0,
            f"=ROUND((S{idx}*200000)/N{idx},3)",     # TRIR 200k
            f"=ROUND((O{idx}*200000)/N{idx},3)",     # LTIR 200k
            f"=ROUND((R{idx}*200000)/N{idx},3)",     # DART 200k
            f"=ROUND((S{idx}*1000000)/N{idx},3)",    # TRIFR 1M
            row["source_system"],
            int(row["source_denominator"]),
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = BODY_FONT
            c.border = THIN_BORDER
            if col_idx in (6, 7, 8):
                c.number_format = "yyyy-mm-dd"
            elif col_idx in (14, 28):
                c.number_format = "#,##0"
            elif col_idx == 22:
                c.number_format = "0.0%"
            elif col_idx in (23, 24, 25, 26):
                c.number_format = "0.000"

    end_row = start_row + len(monthly_rows) - 1
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{end_row}"
    ws.freeze_panes = "F5"
    _auto_fit_columns(ws, min_width=10, max_width=28)
    return end_row


def _build_audit_capa_sheet(wb: openpyxl.Workbook, audit_rows: List[Dict[str, str]]) -> int:
    ws = wb.create_sheet("Audit_CAPA_Tracker")
    headers = [
        "Audit ID", "Site ID", "Site Name", "Region", "Country",
        "Audit Date", "Audit Type", "Control Domain", "Regulatory Clause",
        "Severity", "Finding Summary", "CAPA Owner", "Due Date",
        "Closed Date", "Status", "Days to Close", "Days Overdue",
    ]
    _style_banner(
        ws,
        len(headers),
        "Regulatory Audit & CAPA Action Tracker",
        "Site inspection findings, regulatory clauses, SLA deadlines, and automated overdue aging across 56 global facilities",
    )
    _style_table_headers(ws, 4, headers)

    start_row = 5
    for idx, row in enumerate(audit_rows, start=start_row):
        audit_dt = dt.date.fromisoformat(row["audit_date"])
        due_dt = dt.date.fromisoformat(row["due_date"])
        closed_dt = dt.date.fromisoformat(row["closed_date"]) if row["closed_date"].strip() else None

        vals: List[Any] = [
            row["audit_id"],
            row["site_id"],
            row["site_name"],
            row["region"],
            row["country"],
            audit_dt,
            row["audit_type"],
            row["control_domain"],
            row["regulatory_clause"],
            row["severity"],
            row["finding_summary"],
            row["capa_owner"],
            due_dt,
            closed_dt,
            row["status"],
            f'=IF(N{idx}<>"", N{idx}-F{idx}, "")',
            f'=IF(N{idx}<>"", MAX(0, N{idx}-M{idx}), MAX(0, DATE(2026,12,5)-M{idx}))',
        ]
        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = BODY_FONT
            c.border = THIN_BORDER
            if col_idx in (6, 13, 14):
                c.number_format = "yyyy-mm-dd"

    end_row = start_row + len(audit_rows) - 1
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{end_row}"
    ws.freeze_panes = "D5"

    # Data validation dropdowns
    dv_sev = DataValidation(type="list", formula1="=Lists_Config!$F$5:$F$7", allow_blank=False)
    dv_stat = DataValidation(type="list", formula1="=Lists_Config!$G$5:$G$8", allow_blank=False)
    ws.add_data_validation(dv_sev)
    ws.add_data_validation(dv_stat)
    dv_sev.add(f"J5:J{end_row}")
    dv_stat.add(f"O5:O{end_row}")

    # Conditional formatting on Severity & Status
    ws.conditional_formatting.add(
        f"J5:J{end_row}",
        CellIsRule(operator="equal", formula=['"Critical"'], fill=RED_FILL, font=RED_FONT),
    )
    ws.conditional_formatting.add(
        f"O5:O{end_row}",
        CellIsRule(operator="equal", formula=['"Open - Overdue"'], fill=RED_FILL, font=RED_FONT),
    )
    ws.conditional_formatting.add(
        f"O5:O{end_row}",
        CellIsRule(operator="equal", formula=['"Closed On-Time"'], fill=GREEN_FILL, font=GREEN_FONT),
    )

    _auto_fit_columns(ws, min_width=11, max_width=38)
    return end_row


def _build_site_scorecard_sheet(
    wb: openpyxl.Workbook,
    site_rows: List[Dict[str, str]],
    monthly_end_row: int,
    audit_end_row: int,
) -> int:
    ws = wb.create_sheet("Site_Scorecard")
    headers = [
        "Site ID", "Site Name", "Region", "Country", "City",
        "Latitude", "Longitude", "Facility Type", "Regulatory Framework",
        "Headcount", "Exposure Hours", "Recordable Cases", "LTI Cases",
        "DART Cases", "TRIR (200k)", "LTIR (200k)", "DART Rate (200k)",
        "TRIFR (1M)", "Training %", "Near Miss Rate", "Total Audits",
        "Overdue CAPAs", "Critical Open CAPAs", "CAPA On-Time %",
        "Legacy Lag (d)", "Auto Lag (d)", "Lag Reduction %",
        "Post-Auto SLA %", "Compliance Score", "Risk Index", "Risk Tier",
    ]
    _style_banner(
        ws,
        len(headers),
        "Global Site Compliance Scorecard (56 Facilities)",
        "Live Excel formulas aggregating standardized monthly incident rates, CAPA closure discipline, training, and lag reduction",
    )
    _style_table_headers(ws, 4, headers)

    m_rng_site = f"Monthly_Incident_Log!$A$5:$A${monthly_end_row}"
    m_rng_hrs = f"Monthly_Incident_Log!$N$5:$N${monthly_end_row}"
    m_rng_rec = f"Monthly_Incident_Log!$S$5:$S${monthly_end_row}"
    m_rng_lti = f"Monthly_Incident_Log!$O$5:$O${monthly_end_row}"
    m_rng_dart = f"Monthly_Incident_Log!$R$5:$R${monthly_end_row}"
    m_rng_nm = f"Monthly_Incident_Log!$U$5:$U${monthly_end_row}"
    m_rng_trn = f"Monthly_Incident_Log!$V$5:$V${monthly_end_row}"
    m_rng_phase = f"Monthly_Incident_Log!$I$5:$I${monthly_end_row}"
    m_rng_lag = f"Monthly_Incident_Log!$L$5:$L${monthly_end_row}"
    m_rng_sla = f"Monthly_Incident_Log!$M$5:$M${monthly_end_row}"

    a_rng_site = f"Audit_CAPA_Tracker!$B$5:$B${audit_end_row}"
    a_rng_sev = f"Audit_CAPA_Tracker!$J$5:$J${audit_end_row}"
    a_rng_stat = f"Audit_CAPA_Tracker!$O$5:$O${audit_end_row}"

    start_row = 5
    for idx, row in enumerate(site_rows, start=start_row):
        s_ref = f"A{idx}"
        # Composite 4-pillar score matching src/schema.py exactly in native Excel formulas:
        # 1. Lagging (35): 20*(1 - 0.4*MIN(TRIR/1.5, 2.5)) + 15*(1 - 0.4*MIN(DART/0.85, 2.5))
        # 2. CAPA (30): MAX(0, 30*CAPA_OnTime - 10*CriticalOpen)
        # 3. Leading (20): 14*TrainingPct + 6*MIN(NearMissRate/6, 1)
        # 4. SLA (15): 15*PostAutoSLA
        score_formula = (
            f"=ROUND(MAX(0, MIN(100, "
            f"MAX(0, 20*(1-0.4*MIN(O{idx}/Lists_Config!$B$8, 2.5))) + "
            f"MAX(0, 15*(1-0.4*MIN(Q{idx}/Lists_Config!$B$9, 2.5))) + "
            f"MAX(0, 30*X{idx} - 10*W{idx}) + "
            f"14*S{idx} + 6*MIN(T{idx}/6, 1) + "
            f"15*AB{idx}"
            f")), 1)"
        )

        vals: List[Any] = [
            row["site_id"],
            row["site_name"],
            row["region"],
            row["country"],
            row["city"],
            float(row["latitude"]),
            float(row["longitude"]),
            row["facility_type"],
            row["regulatory_framework"],
            int(row["headcount"]),
            f"=SUMIFS({m_rng_hrs}, {m_rng_site}, {s_ref})",                 # K: Exposure Hours
            f"=SUMIFS({m_rng_rec}, {m_rng_site}, {s_ref})",                 # L: Recordable Cases
            f"=SUMIFS({m_rng_lti}, {m_rng_site}, {s_ref})",                 # M: LTI Cases
            f"=SUMIFS({m_rng_dart}, {m_rng_site}, {s_ref})",                # N: DART Cases
            f"=ROUND((L{idx}*200000)/K{idx}, 3)",                           # O: TRIR 200k
            f"=ROUND((M{idx}*200000)/K{idx}, 3)",                           # P: LTIR 200k
            f"=ROUND((N{idx}*200000)/K{idx}, 3)",                           # Q: DART 200k
            f"=ROUND((L{idx}*1000000)/K{idx}, 3)",                          # R: TRIFR 1M
            f"=AVERAGEIFS({m_rng_trn}, {m_rng_site}, {s_ref})",             # S: Training %
            f"=ROUND((SUMIFS({m_rng_nm}, {m_rng_site}, {s_ref})*200000)/K{idx}, 2)",  # T: Near Miss Rate
            f"=COUNTIF({a_rng_site}, {s_ref})",                             # U: Total Audits
            f'=COUNTIFS({a_rng_site}, {s_ref}, {a_rng_stat}, "Open - Overdue")',      # V: Overdue CAPAs
            f'=COUNTIFS({a_rng_site}, {s_ref}, {a_rng_sev}, "Critical", {a_rng_stat}, "Open*")',  # W: Critical Open
            (
                f'=IF((COUNTIFS({a_rng_site},{s_ref},{a_rng_stat},"Closed*")+COUNTIFS({a_rng_site},{s_ref},{a_rng_stat},"Open - Overdue"))>0,'
                f'COUNTIFS({a_rng_site},{s_ref},{a_rng_stat},"Closed On-Time")/'
                f'(COUNTIFS({a_rng_site},{s_ref},{a_rng_stat},"Closed*")+COUNTIFS({a_rng_site},{s_ref},{a_rng_stat},"Open - Overdue")), 1)'
            ),                                                              # X: CAPA On-Time %
            f'=ROUND(AVERAGEIFS({m_rng_lag}, {m_rng_site}, {s_ref}, {m_rng_phase}, "Legacy_Manual"), 2)',  # Y: Legacy Lag
            f'=ROUND(AVERAGEIFS({m_rng_lag}, {m_rng_site}, {s_ref}, {m_rng_phase}, "VBA_Automated"), 2)',  # Z: Auto Lag
            f"=IF(Y{idx}>0, (Y{idx}-Z{idx})/Y{idx}, 0)",                    # AA: Lag Reduction %
            f'=COUNTIFS({m_rng_site}, {s_ref}, {m_rng_phase}, "VBA_Automated", {m_rng_sla}, "Yes")/MAX(1, COUNTIFS({m_rng_site}, {s_ref}, {m_rng_phase}, "VBA_Automated"))',  # AB: Post-Auto SLA %
            score_formula,                                                  # AC: Compliance Score
            f"=ROUND(100-AC{idx}, 1)",                                      # AD: Risk Index
            f'=IF(OR(AC{idx}<55, W{idx}>=2), "Critical", IF(OR(AC{idx}<70, W{idx}=1), "High", IF(AC{idx}<85, "Moderate", "Low")))',  # AE: Risk Tier
        ]

        for col_idx, val in enumerate(vals, start=1):
            c = ws.cell(row=idx, column=col_idx, value=val)
            c.font = BOLD_FONT if col_idx in (1, 29, 31) else BODY_FONT
            c.border = THIN_BORDER
            if col_idx in (6, 7):
                c.number_format = "0.0000"
            elif col_idx in (10, 11, 12, 13, 14, 21, 22, 23):
                c.number_format = "#,##0"
            elif col_idx in (15, 16, 17, 18):
                c.number_format = "0.000"
            elif col_idx in (19, 24, 27, 28):
                c.number_format = "0.0%"
            elif col_idx in (20, 25, 26):
                c.number_format = "0.00"
            elif col_idx in (29, 30):
                c.number_format = "0.0"

    end_row = start_row + len(site_rows) - 1
    ws.auto_filter.ref = f"A4:{get_column_letter(len(headers))}{end_row}"
    ws.freeze_panes = "D5"

    # Conditional formatting
    ws.conditional_formatting.add(
        f"AC5:AC{end_row}",
        ColorScaleRule(
            start_type="num", start_value=50, start_color="FCA5A5",
            mid_type="num", mid_value=75, mid_color="FDE68A",
            end_type="num", end_value=95, end_color="86EFAC",
        ),
    )
    ws.conditional_formatting.add(
        f"AE5:AE{end_row}",
        CellIsRule(operator="equal", formula=['"Critical"'], fill=RED_FILL, font=RED_FONT),
    )
    ws.conditional_formatting.add(
        f"AE5:AE{end_row}",
        CellIsRule(operator="equal", formula=['"High"'], fill=AMBER_FILL, font=AMBER_FONT),
    )
    ws.conditional_formatting.add(
        f"AE5:AE{end_row}",
        CellIsRule(operator="equal", formula=['"Moderate"'], fill=YELLOW_FILL, font=YELLOW_FONT),
    )
    ws.conditional_formatting.add(
        f"AE5:AE{end_row}",
        CellIsRule(operator="equal", formula=['"Low"'], fill=GREEN_FILL, font=GREEN_FONT),
    )

    _auto_fit_columns(ws, min_width=10, max_width=32)
    return end_row


def _build_executive_scorecard(
    wb: openpyxl.Workbook,
    site_end_row: int,
    monthly_end_row: int,
    audit_end_row: int,
) -> None:
    ws = wb.create_sheet("Executive_Scorecard", 0)
    ws.views.sheetView[0].showGridLines = True

    _style_banner(
        ws,
        10,
        "OSHA & HSE GLOBAL COMPLIANCE SCORECARD — EXECUTIVE SUMMARY",
        "Unified Multi-Region Regulatory BI Tracker | 56 Sites Across NA, EMEA, APAC & LATAM | Live Formulas",
    )

    s_rng_reg = f"Site_Scorecard!$C$5:$C${site_end_row}"
    s_rng_hc = f"Site_Scorecard!$J$5:$J${site_end_row}"
    s_rng_hrs = f"Site_Scorecard!$K$5:$K${site_end_row}"
    s_rng_rec = f"Site_Scorecard!$L$5:$L${site_end_row}"
    s_rng_lti = f"Site_Scorecard!$M$5:$M${site_end_row}"
    s_rng_dart = f"Site_Scorecard!$N$5:$N${site_end_row}"
    s_rng_overdue = f"Site_Scorecard!$V$5:$V${site_end_row}"
    s_rng_crit = f"Site_Scorecard!$W$5:$W${site_end_row}"
    s_rng_score = f"Site_Scorecard!$AC$5:$AC${site_end_row}"
    s_rng_tier = f"Site_Scorecard!$AE$5:$AE${site_end_row}"

    m_rng_reg = f"Monthly_Incident_Log!$C$5:$C${monthly_end_row}"
    m_rng_phase = f"Monthly_Incident_Log!$I$5:$I${monthly_end_row}"
    m_rng_lag = f"Monthly_Incident_Log!$L$5:$L${monthly_end_row}"

    # KPI Card Strip (Rows 4-6)
    kpis = [
        ("TOTAL SITES", f"=COUNTA(Site_Scorecard!A5:A{site_end_row})", "0"),
        ("GLOBAL HEADCOUNT", f"=SUM({s_rng_hc})", "#,##0"),
        ("GLOBAL TRIR (200K)", f"=ROUND((SUM({s_rng_rec})*200000)/SUM({s_rng_hrs}),3)", "0.000"),
        ("GLOBAL DART (200K)", f"=ROUND((SUM({s_rng_dart})*200000)/SUM({s_rng_hrs}),3)", "0.000"),
        ("GLOBAL TRIFR (1M)", f"=ROUND((SUM({s_rng_rec})*1000000)/SUM({s_rng_hrs}),3)", "0.000"),
        ("AVG COMPLIANCE SCORE", f"=ROUND(AVERAGE({s_rng_score}),1)", "0.0"),
        ("LEGACY MEAN LAG (DAYS)", f'=ROUND(AVERAGEIF({m_rng_phase},"Legacy_Manual",{m_rng_lag}),2)', "0.00"),
        ("AUTO MEAN LAG (DAYS)", f'=ROUND(AVERAGEIF({m_rng_phase},"VBA_Automated",{m_rng_lag}),2)', "0.00"),
        ("LAG REDUCTION %", "=(G5-H5)/G5", "0.0%"),
        ("OPEN OVERDUE CAPAs", f'=COUNTIF(Audit_CAPA_Tracker!O5:O{audit_end_row},"Open - Overdue")', "#,##0"),
    ]

    ws.row_dimensions[4].height = 20
    ws.row_dimensions[5].height = 30
    for idx, (label, formula, num_fmt) in enumerate(kpis, start=1):
        lbl_cell = ws.cell(row=4, column=idx, value=label)
        lbl_cell.font = KPI_LABEL_FONT
        lbl_cell.fill = SUBHEADER_FILL
        lbl_cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        lbl_cell.border = THIN_BORDER

        val_cell = ws.cell(row=5, column=idx, value=formula)
        val_cell.font = Font(name="Calibri", size=14, bold=True, color="166534" if idx == 9 else NAVY)
        val_cell.fill = PatternFill("solid", fgColor="DCFCE7" if idx == 9 else WHITE)
        val_cell.alignment = Alignment(horizontal="center", vertical="center")
        val_cell.number_format = num_fmt
        val_cell.border = THIN_BORDER

    # Section 1: Regional Compliance & Safety Scorecard (Rows 8-13)
    ws.cell(row=7, column=1, value="REGIONAL COMPLIANCE & STANDARDIZED SAFETY PERFORMANCE").font = BOLD_FONT
    reg_headers = [
        "Region", "Sites", "Headcount", "Exposure Hours", "TRIR (200k)",
        "LTIR (200k)", "DART Rate (200k)", "TRIFR (1M)", "Avg Compliance Score", "Critical Open CAPAs",
    ]
    _style_table_headers(ws, 8, reg_headers)

    regions = ["NA", "EMEA", "APAC", "LATAM"]
    for i, reg in enumerate(regions, start=9):
        r_ref = f"A{i}"
        vals = [
            reg,
            f"=COUNTIF({s_rng_reg}, {r_ref})",
            f"=SUMIF({s_rng_reg}, {r_ref}, {s_rng_hc})",
            f"=SUMIF({s_rng_reg}, {r_ref}, {s_rng_hrs})",
            f"=ROUND((SUMIF({s_rng_reg}, {r_ref}, {s_rng_rec})*200000)/D{i}, 3)",
            f"=ROUND((SUMIF({s_rng_reg}, {r_ref}, {s_rng_lti})*200000)/D{i}, 3)",
            f"=ROUND((SUMIF({s_rng_reg}, {r_ref}, {s_rng_dart})*200000)/D{i}, 3)",
            f"=ROUND((SUMIF({s_rng_reg}, {r_ref}, {s_rng_rec})*1000000)/D{i}, 3)",
            f"=ROUND(AVERAGEIF({s_rng_reg}, {r_ref}, {s_rng_score}), 1)",
            f"=SUMIF({s_rng_reg}, {r_ref}, {s_rng_crit})",
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=i, column=c_idx, value=v)
            c.font = BOLD_FONT if c_idx == 1 else BODY_FONT
            c.border = THIN_BORDER
            if c_idx in (2, 3, 4, 10):
                c.number_format = "#,##0"
            elif c_idx in (5, 6, 7, 8):
                c.number_format = "0.000"
            elif c_idx == 9:
                c.number_format = "0.0"

    # Global total row
    tot_row = 13
    tot_vals = [
        "GLOBAL TOTAL",
        "=SUM(B9:B12)",
        "=SUM(C9:C12)",
        "=SUM(D9:D12)",
        f"=ROUND((SUM({s_rng_rec})*200000)/D13,3)",
        f"=ROUND((SUM({s_rng_lti})*200000)/D13,3)",
        f"=ROUND((SUM({s_rng_dart})*200000)/D13,3)",
        f"=ROUND((SUM({s_rng_rec})*1000000)/D13,3)",
        f"=ROUND(AVERAGE({s_rng_score}), 1)",
        "=SUM(J9:J12)",
    ]
    for c_idx, v in enumerate(tot_vals, start=1):
        c = ws.cell(row=tot_row, column=c_idx, value=v)
        c.font = BOLD_FONT
        c.fill = SUBHEADER_FILL
        c.border = THIN_BORDER
        if c_idx in (2, 3, 4, 10):
            c.number_format = "#,##0"
        elif c_idx in (5, 6, 7, 8):
            c.number_format = "0.000"
        elif c_idx == 9:
            c.number_format = "0.0"

    # Section 2: Compliance Reporting Lag Before vs After Automation (Rows 15-21)
    ws.cell(row=15, column=1, value="COMPLIANCE REPORTING LAG REDUCTION (LEGACY MANUAL VS. VBA AUTOMATED)").font = BOLD_FONT
    lag_headers = ["Region", "Legacy Manual Lag (d)", "VBA Automated Lag (d)", "Days Saved", "Lag Reduction %"]
    for c_idx, h in enumerate(lag_headers, start=1):
        c = ws.cell(row=16, column=c_idx, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = THIN_BORDER
    ws.row_dimensions[16].height = 24

    for i, reg in enumerate(regions, start=17):
        r_ref = f"A{i}"
        vals = [
            reg,
            f'=ROUND(AVERAGEIFS({m_rng_lag}, {m_rng_reg}, {r_ref}, {m_rng_phase}, "Legacy_Manual"), 2)',
            f'=ROUND(AVERAGEIFS({m_rng_lag}, {m_rng_reg}, {r_ref}, {m_rng_phase}, "VBA_Automated"), 2)',
            f"=ROUND(B{i}-C{i}, 2)",
            f"=IF(B{i}>0, (B{i}-C{i})/B{i}, 0)",
        ]
        for c_idx, v in enumerate(vals, start=1):
            c = ws.cell(row=i, column=c_idx, value=v)
            c.font = BOLD_FONT if c_idx == 1 else BODY_FONT
            c.border = THIN_BORDER
            if c_idx in (2, 3, 4):
                c.number_format = "0.00"
            elif c_idx == 5:
                c.number_format = "0.0%"

    # Section 3: Risk Tier Breakdown (Columns G-J, Rows 15-20)
    ws.cell(row=15, column=7, value="SITE RISK TIER BREAKDOWN").font = BOLD_FONT
    tier_headers = ["Risk Tier", "Site Count", "% of Global Sites", "Open Overdue CAPAs"]
    for offset, h in enumerate(tier_headers):
        c = ws.cell(row=16, column=7 + offset, value=h)
        c.fill = HEADER_FILL
        c.font = HEADER_FONT
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = THIN_BORDER

    for i, tier in enumerate(["Critical", "High", "Moderate", "Low"], start=17):
        t_ref = f"G{i}"
        vals = [
            tier,
            f"=COUNTIF({s_rng_tier}, {t_ref})",
            f"=H{i}/$B$13",
            f"=SUMIF({s_rng_tier}, {t_ref}, {s_rng_overdue})",
        ]
        for offset, v in enumerate(vals):
            c = ws.cell(row=i, column=7 + offset, value=v)
            c.font = BOLD_FONT if offset == 0 else BODY_FONT
            c.border = THIN_BORDER
            if offset in (1, 3):
                c.number_format = "#,##0"
            elif offset == 2:
                c.number_format = "0.0%"

    # Chart 1: Reporting Lag Comparison by Region
    chart_lag = BarChart()
    chart_lag.type = "col"
    chart_lag.grouping = "clustered"
    chart_lag.title = "Reporting Lag Reduction: Legacy Manual vs. VBA Automated (Days)"
    chart_lag.y_axis.title = "Mean Days After Month-End"
    data_ref = Reference(ws, min_col=2, max_col=3, min_row=16, max_row=20)
    cats_ref = Reference(ws, min_col=1, min_row=17, max_row=20)
    chart_lag.add_data(data_ref, titles_from_data=True)
    chart_lag.set_categories(cats_ref)
    chart_lag.width = 15
    chart_lag.height = 9
    ws.add_chart(chart_lag, "A23")

    # Chart 2: Standardized Regional TRIR (per 200,000 hrs)
    chart_trir = BarChart()
    chart_trir.type = "col"
    chart_trir.title = "Standardized TRIR by Region (per 200,000 Hours)"
    chart_trir.y_axis.title = "TRIR (200k)"
    trir_data = Reference(ws, min_col=5, max_col=5, min_row=8, max_row=12)
    trir_cats = Reference(ws, min_col=1, min_row=9, max_row=12)
    chart_trir.add_data(trir_data, titles_from_data=True)
    chart_trir.set_categories(trir_cats)
    chart_trir.legend = None
    chart_trir.width = 14
    chart_trir.height = 9
    ws.add_chart(chart_trir, "F23")

    for col_idx in range(1, 11):
        ws.column_dimensions[get_column_letter(col_idx)].width = 20


def build_workbook() -> Path:
    OUTPUT_DIR.mkdir(parents=True, exist_ok=True)
    site_rows = _load_csv(PROCESSED_DIR / "site_scorecard.csv")
    monthly_rows = _load_csv(PROCESSED_DIR / "standardized_monthly_metrics.csv")
    audit_rows = _load_csv(PROCESSED_DIR / "audit_capas_enriched.csv")

    wb = openpyxl.Workbook()
    # Remove default blank sheet
    wb.remove(wb.active)

    _build_lists_config(wb)
    _build_crosswalk_sheet(wb)
    monthly_end = _build_monthly_log_sheet(wb, monthly_rows)
    audit_end = _build_audit_capa_sheet(wb, audit_rows)
    site_end = _build_site_scorecard_sheet(wb, site_rows, monthly_end, audit_end)
    _build_executive_scorecard(wb, site_end, monthly_end, audit_end)

    wb.save(WORKBOOK_PATH)
    return WORKBOOK_PATH


if __name__ == "__main__":
    out_path = build_workbook()
    print(f"Generated Excel workbook: {out_path}")
