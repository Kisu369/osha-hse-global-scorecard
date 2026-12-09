"""Multi-Region OSHA & HSE ETL Standardization, Scoring, and BI Export Engine.

Ingests heterogeneous regional CSV exports (NA, EMEA, APAC, LATAM), harmonizes
dates, exposure hours, and rate denominators (200,000 OSHA vs 1,000,000 ISO 45001),
computes composite site compliance & risk scores, persists to SQLite, and exports
Tableau-ready flat files + JSON snapshot for the global scorecard UI.
"""

from __future__ import annotations

import csv
import datetime as dt
import json
import sqlite3
from collections import defaultdict
from pathlib import Path
from typing import Any, Dict, List, Tuple

from src.schema import (
    ISO_BASE_HOURS,
    OSHA_BASE_HOURS,
    REGIONAL_CROSSWALK,
    SLA_TARGET_LAG_DAYS,
    compute_compliance_and_risk_score,
    compute_osha_rate,
)


PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"
PROCESSED_DIR = PROJECT_ROOT / "data" / "processed"
TABLEAU_DIR = PROJECT_ROOT / "data" / "tableau"


def _parse_date(raw: str, fmt: str) -> dt.date:
    return dt.datetime.strptime(raw.strip(), fmt).date()


def _load_sites() -> Dict[str, Dict[str, Any]]:
    sites: Dict[str, Dict[str, Any]] = {}
    with (RAW_DIR / "site_master_raw.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sites[row["Site_ID"]] = {
                "site_id": row["Site_ID"],
                "site_name": row["Site_Name"],
                "region": row["Region"],
                "country": row["Country"],
                "iso3": row["ISO3"],
                "city": row["City"],
                "latitude": float(row["Latitude"]),
                "longitude": float(row["Longitude"]),
                "facility_type": row["Facility_Type"],
                "regulatory_framework": row["Regulatory_Framework"],
                "native_denominator": int(row["Native_Denominator"]),
                "headcount": int(row["Headcount"]),
            }
    return sites


def _normalize_record(
    site: Dict[str, Any],
    period_end: dt.date,
    sub_date: dt.date,
    rec_date: dt.date,
    phase: str,
    exposure_hours: float,
    lti_cases: int,
    restricted_cases: int,
    other_recordable: int,
    lost_days: int,
    near_misses: int,
    training_pct: float,
    source_denominator: int,
    source_system: str,
) -> Dict[str, Any]:
    total_recordable = lti_cases + restricted_cases + other_recordable
    dart_cases = lti_cases + restricted_cases

    trir_200k = compute_osha_rate(total_recordable, exposure_hours, OSHA_BASE_HOURS)
    ltir_200k = compute_osha_rate(lti_cases, exposure_hours, OSHA_BASE_HOURS)
    dart_200k = compute_osha_rate(dart_cases, exposure_hours, OSHA_BASE_HOURS)
    severity_200k = compute_osha_rate(lost_days, exposure_hours, OSHA_BASE_HOURS)
    near_miss_200k = compute_osha_rate(near_misses, exposure_hours, OSHA_BASE_HOURS)

    trifr_1m = compute_osha_rate(total_recordable, exposure_hours, ISO_BASE_HOURS)
    ltifr_1m = compute_osha_rate(lti_cases, exposure_hours, ISO_BASE_HOURS)

    sub_lag = (sub_date - period_end).days
    rec_lag = (rec_date - sub_date).days
    total_lag = (rec_date - period_end).days

    return {
        "site_id": site["site_id"],
        "site_name": site["site_name"],
        "region": site["region"],
        "country": site["country"],
        "iso3": site["iso3"],
        "city": site["city"],
        "facility_type": site["facility_type"],
        "regulatory_framework": site["regulatory_framework"],
        "source_system": source_system,
        "source_denominator": source_denominator,
        "period_month": period_end.strftime("%Y-%m"),
        "period_end_date": period_end.isoformat(),
        "submission_date": sub_date.isoformat(),
        "reconciliation_date": rec_date.isoformat(),
        "automation_phase": phase,
        "submission_lag_days": sub_lag,
        "reconciliation_lag_days": rec_lag,
        "total_reporting_lag_days": total_lag,
        "sla_met": 1 if total_lag <= SLA_TARGET_LAG_DAYS else 0,
        "exposure_hours": round(exposure_hours, 1),
        "lti_cases": lti_cases,
        "restricted_cases": restricted_cases,
        "other_recordable_cases": other_recordable,
        "dart_cases": dart_cases,
        "total_recordable_cases": total_recordable,
        "lost_workdays": lost_days,
        "near_miss_count": near_misses,
        "training_completion_pct": round(training_pct, 1),
        "trir_200k": trir_200k,
        "ltir_200k": ltir_200k,
        "dart_rate_200k": dart_200k,
        "severity_rate_200k": severity_200k,
        "near_miss_rate_200k": near_miss_200k,
        "trifr_1m": trifr_1m,
        "ltifr_1m": ltifr_1m,
    }


def _ingest_regional_logs(sites: Dict[str, Dict[str, Any]]) -> Tuple[List[Dict[str, Any]], List[str]]:
    records: List[Dict[str, Any]] = []
    qa_warnings: List[str] = []

    # 1. North America (OSHA 200k, MM/DD/YYYY)
    with (RAW_DIR / "na_osha_logs.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sid = row["Site_ID"]
            hrs = float(row["Exposure_Hours"])
            req_t = float(row["Required_Training_Hrs"])
            comp_t = float(row["Completed_Training_Hrs"])
            train_pct = (comp_t / req_t * 100.0) if req_t > 0 else 0.0
            rec = _normalize_record(
                site=sites[sid],
                period_end=_parse_date(row["Reporting_Period_End"], "%m/%d/%Y"),
                sub_date=_parse_date(row["Submission_Date"], "%m/%d/%Y"),
                rec_date=_parse_date(row["Reconciliation_Date"], "%m/%d/%Y"),
                phase=row["Automation_Phase"],
                exposure_hours=hrs,
                lti_cases=int(row["DAFW_Cases"]),
                restricted_cases=int(row["DJTR_Cases"]),
                other_recordable=int(row["Other_Recordable_Cases"]),
                lost_days=int(row["Days_Away_Restricted"]),
                near_misses=int(row["Near_Miss_Count"]),
                training_pct=train_pct,
                source_denominator=200_000,
                source_system="NA_OSHA_300_CSV",
            )
            reported_trir = float(row["Reported_TRIR_200k"])
            if abs(rec["trir_200k"] - reported_trir) > 0.01:
                qa_warnings.append(f"TRIR mismatch {sid} {rec['period_month']}: {reported_trir} vs {rec['trir_200k']}")
            records.append(rec)

    # 2. EMEA (ISO 45001 1M, DD/MM/YYYY)
    with (RAW_DIR / "emea_iso45001_logs.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sid = row["Facility_Code"]
            hrs = float(row["Exposure_Man_Hours"])
            rec = _normalize_record(
                site=sites[sid],
                period_end=_parse_date(row["Period_Close_Date"], "%d/%m/%Y"),
                sub_date=_parse_date(row["Submitted_On"], "%d/%m/%Y"),
                rec_date=_parse_date(row["Published_On"], "%d/%m/%Y"),
                phase=row["Workflow_Mode"],
                exposure_hours=hrs,
                lti_cases=int(row["LTI_Cases"]),
                restricted_cases=int(row["Restricted_Work_Cases"]),
                other_recordable=int(row["Medical_Treatment_Cases"]),
                lost_days=int(row["Lost_Workdays"]),
                near_misses=int(row["Hazard_Observations"]),
                training_pct=float(row["Training_Completion_Pct"]),
                source_denominator=1_000_000,
                source_system="EMEA_ISO45001_CSV",
            )
            # Verify 1M-to-200k conversion consistency
            reported_trifr_1m = float(row["Regional_TRIFR_1M"])
            if abs(rec["trir_200k"] - (reported_trifr_1m * 0.2)) > 0.01:
                qa_warnings.append(f"EMEA 1M conversion mismatch {sid} {rec['period_month']}")
            records.append(rec)

    # 3. APAC (1M, YYYY/MM/DD, FTE * Shift Hrs)
    with (RAW_DIR / "apac_hse_logs.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sid = row["Plant_ID"]
            hrs = float(row["Active_FTE"]) * float(row["Avg_Monthly_Shift_Hrs"])
            req_t = float(row["HSE_Training_Hrs_Req"])
            comp_t = float(row["HSE_Training_Hrs_Done"])
            train_pct = (comp_t / req_t * 100.0) if req_t > 0 else 0.0
            rec = _normalize_record(
                site=sites[sid],
                period_end=_parse_date(row["Month_End"], "%Y/%m/%d"),
                sub_date=_parse_date(row["Submit_Dt"], "%Y/%m/%d"),
                rec_date=_parse_date(row["Verified_Dt"], "%Y/%m/%d"),
                phase=row["Process_Stage"],
                exposure_hours=hrs,
                lti_cases=int(row["Lost_Time_Injuries"]),
                restricted_cases=int(row["Light_Duty_Cases"]),
                other_recordable=int(row["Med_Treat_Illness"]),
                lost_days=int(row["Lost_Days"]),
                near_misses=int(row["Near_Miss_Reports"]),
                training_pct=train_pct,
                source_denominator=int(row["Base_Rate_Denominator"]),
                source_system="APAC_WSH_CSV",
            )
            records.append(rec)

    # 4. LATAM (Mixed 200k/1M, DD-MM-YYYY)
    with (RAW_DIR / "latam_ehs_logs.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sid = row["Codigo_Planta"]
            hrs = float(row["Horas_Hombre"])
            rec = _normalize_record(
                site=sites[sid],
                period_end=_parse_date(row["Fecha_Cierre"], "%d-%m-%Y"),
                sub_date=_parse_date(row["Fecha_Envio"], "%d-%m-%Y"),
                rec_date=_parse_date(row["Fecha_Validacion"], "%d-%m-%Y"),
                phase=row["Fase_Reporte"],
                exposure_hours=hrs,
                lti_cases=int(row["Casos_Incapacidad"]),
                restricted_cases=int(row["Trabajo_Restringido"]),
                other_recordable=int(row["Atencion_Medica"]),
                lost_days=int(row["Dias_Perdidos"]),
                near_misses=int(row["Cuasi_Accidentes"]),
                training_pct=float(row["Capacitacion_Pct"]),
                source_denominator=int(row["Denominador_Local"]),
                source_system="LATAM_EHS_CSV",
            )
            records.append(rec)

    records.sort(key=lambda r: (r["period_month"], r["region"], r["site_id"]))
    return records, qa_warnings


def _ingest_audits(sites: Dict[str, Dict[str, Any]]) -> List[Dict[str, Any]]:
    audits: List[Dict[str, Any]] = []
    ref_cutoff = dt.date(2026, 12, 5)
    with (RAW_DIR / "audit_capa_logs.csv").open("r", encoding="utf-8") as f:
        for row in csv.DictReader(f):
            sid = row["Site_ID"]
            site = sites[sid]
            audit_dt = dt.date.fromisoformat(row["Audit_Date"])
            due_dt = dt.date.fromisoformat(row["Due_Date"])
            closed_str = row["Closed_Date"].strip()
            if closed_str:
                closed_dt = dt.date.fromisoformat(closed_str)
                days_to_close = (closed_dt - audit_dt).days
                days_overdue = max(0, (closed_dt - due_dt).days)
            else:
                days_to_close = None
                days_overdue = max(0, (ref_cutoff - due_dt).days)

            audits.append({
                "audit_id": row["Audit_ID"],
                "site_id": sid,
                "site_name": site["site_name"],
                "region": site["region"],
                "country": site["country"],
                "audit_date": row["Audit_Date"],
                "audit_month": row["Audit_Date"][:7],
                "audit_type": row["Audit_Type"],
                "control_domain": row["Control_Domain"],
                "regulatory_clause": row["Regulatory_Clause"],
                "severity": row["Severity"],
                "finding_summary": row["Finding_Summary"],
                "capa_owner": row["CAPA_Owner"],
                "due_date": row["Due_Date"],
                "closed_date": closed_str,
                "status": row["Status"],
                "days_to_close": days_to_close,
                "days_overdue": days_overdue,
            })
    return audits


def _build_site_scorecard(
    sites: Dict[str, Dict[str, Any]],
    monthly_records: List[Dict[str, Any]],
    audits: List[Dict[str, Any]],
) -> List[Dict[str, Any]]:
    by_site_monthly: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for r in monthly_records:
        by_site_monthly[r["site_id"]].append(r)

    by_site_audits: Dict[str, List[Dict[str, Any]]] = defaultdict(list)
    for a in audits:
        by_site_audits[a["site_id"]].append(a)

    scorecard: List[Dict[str, Any]] = []
    for sid, site in sites.items():
        m_list = by_site_monthly[sid]
        a_list = by_site_audits[sid]

        total_hours = sum(r["exposure_hours"] for r in m_list)
        total_rec = sum(r["total_recordable_cases"] for r in m_list)
        total_lti = sum(r["lti_cases"] for r in m_list)
        total_dart = sum(r["dart_cases"] for r in m_list)
        total_lost_days = sum(r["lost_workdays"] for r in m_list)
        total_nm = sum(r["near_miss_count"] for r in m_list)
        avg_training = sum(r["training_completion_pct"] for r in m_list) / len(m_list)

        trir = compute_osha_rate(total_rec, total_hours, OSHA_BASE_HOURS)
        ltir = compute_osha_rate(total_lti, exposure_hours := total_hours, OSHA_BASE_HOURS)
        dart = compute_osha_rate(total_dart, exposure_hours, OSHA_BASE_HOURS)
        severity = compute_osha_rate(total_lost_days, exposure_hours, OSHA_BASE_HOURS)
        nm_rate = compute_osha_rate(total_nm, exposure_hours, OSHA_BASE_HOURS)
        trifr_1m = compute_osha_rate(total_rec, exposure_hours, ISO_BASE_HOURS)
        ltifr_1m = compute_osha_rate(total_lti, exposure_hours, ISO_BASE_HOURS)

        legacy_lags = [r["total_reporting_lag_days"] for r in m_list if r["automation_phase"] == "Legacy_Manual"]
        auto_lags = [r["total_reporting_lag_days"] for r in m_list if r["automation_phase"] == "VBA_Automated"]
        avg_lag_legacy = round(sum(legacy_lags) / len(legacy_lags), 2) if legacy_lags else 0.0
        avg_lag_auto = round(sum(auto_lags) / len(auto_lags), 2) if auto_lags else 0.0
        lag_reduction_pct = round(((avg_lag_legacy - avg_lag_auto) / avg_lag_legacy) * 100.0, 1) if avg_lag_legacy > 0 else 0.0
        sla_on_time_pct = round((sum(r["sla_met"] for r in m_list if r["automation_phase"] == "VBA_Automated") / max(1, len(auto_lags))) * 100.0, 1)

        total_findings = len(a_list)
        closed_on_time = sum(1 for a in a_list if a["status"] == "Closed On-Time")
        closed_late = sum(1 for a in a_list if a["status"] == "Closed Late")
        open_in_prog = sum(1 for a in a_list if a["status"] == "Open - In Progress")
        open_overdue = sum(1 for a in a_list if a["status"] == "Open - Overdue")
        critical_open = sum(1 for a in a_list if a["severity"] == "Critical" and a["status"].startswith("Open"))

        due_eligible = closed_on_time + closed_late + open_overdue
        capa_on_time_pct = round((closed_on_time / due_eligible) * 100.0, 1) if due_eligible > 0 else 100.0

        comp_score, risk_index, risk_tier = compute_compliance_and_risk_score(
            trir=trir,
            dart_rate=dart,
            capa_on_time_pct=capa_on_time_pct,
            critical_open_capas=critical_open,
            training_pct=avg_training,
            near_miss_rate=nm_rate,
            sla_on_time_pct=sla_on_time_pct,
        )

        scorecard.append({
            **site,
            "total_exposure_hours": round(total_hours, 1),
            "total_recordable_cases": total_rec,
            "lti_cases": total_lti,
            "dart_cases": total_dart,
            "lost_workdays": total_lost_days,
            "near_miss_count": total_nm,
            "trir_200k": trir,
            "ltir_200k": ltir,
            "dart_rate_200k": dart,
            "severity_rate_200k": severity,
            "near_miss_rate_200k": nm_rate,
            "trifr_1m": trifr_1m,
            "ltifr_1m": ltifr_1m,
            "training_completion_pct": round(avg_training, 1),
            "total_findings": total_findings,
            "closed_on_time": closed_on_time,
            "closed_late": closed_late,
            "open_in_progress": open_in_prog,
            "open_overdue": open_overdue,
            "critical_open_capas": critical_open,
            "capa_on_time_pct": capa_on_time_pct,
            "avg_lag_legacy_days": avg_lag_legacy,
            "avg_lag_automated_days": avg_lag_auto,
            "lag_reduction_pct": lag_reduction_pct,
            "post_auto_sla_pct": sla_on_time_pct,
            "compliance_score": comp_score,
            "risk_index": risk_index,
            "risk_tier": risk_tier,
        })

    scorecard.sort(key=lambda s: (s["compliance_score"], -s["trir_200k"]))
    return scorecard


def _write_csv(path: Path, rows: List[Dict[str, Any]]) -> None:
    if not rows:
        return
    with path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.DictWriter(f, fieldnames=list(rows[0].keys()))
        writer.writeheader()
        writer.writerows(rows)


def _persist_sqlite(
    db_path: Path,
    sites: List[Dict[str, Any]],
    monthly: List[Dict[str, Any]],
    audits: List[Dict[str, Any]],
    scorecard: List[Dict[str, Any]],
) -> None:
    if db_path.exists():
        db_path.unlink()
    conn = sqlite3.connect(str(db_path))
    try:
        cur = conn.cursor()
        cur.executescript(
            """
            CREATE TABLE sites (
                site_id TEXT PRIMARY KEY,
                site_name TEXT,
                region TEXT,
                country TEXT,
                iso3 TEXT,
                city TEXT,
                latitude REAL,
                longitude REAL,
                facility_type TEXT,
                regulatory_framework TEXT,
                native_denominator INTEGER,
                headcount INTEGER
            );
            CREATE TABLE standardized_monthly_metrics (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                site_id TEXT,
                region TEXT,
                period_month TEXT,
                period_end_date TEXT,
                submission_date TEXT,
                reconciliation_date TEXT,
                automation_phase TEXT,
                submission_lag_days INTEGER,
                reconciliation_lag_days INTEGER,
                total_reporting_lag_days INTEGER,
                sla_met INTEGER,
                exposure_hours REAL,
                lti_cases INTEGER,
                restricted_cases INTEGER,
                other_recordable_cases INTEGER,
                dart_cases INTEGER,
                total_recordable_cases INTEGER,
                lost_workdays INTEGER,
                near_miss_count INTEGER,
                training_completion_pct REAL,
                trir_200k REAL,
                ltir_200k REAL,
                dart_rate_200k REAL,
                severity_rate_200k REAL,
                near_miss_rate_200k REAL,
                trifr_1m REAL,
                ltifr_1m REAL,
                source_system TEXT,
                source_denominator INTEGER
            );
            CREATE TABLE audit_capas (
                audit_id TEXT PRIMARY KEY,
                site_id TEXT,
                region TEXT,
                audit_date TEXT,
                audit_month TEXT,
                audit_type TEXT,
                control_domain TEXT,
                regulatory_clause TEXT,
                severity TEXT,
                finding_summary TEXT,
                capa_owner TEXT,
                due_date TEXT,
                closed_date TEXT,
                status TEXT,
                days_to_close INTEGER,
                days_overdue INTEGER
            );
            CREATE TABLE site_scorecard (
                site_id TEXT PRIMARY KEY,
                site_name TEXT,
                region TEXT,
                country TEXT,
                iso3 TEXT,
                city TEXT,
                latitude REAL,
                longitude REAL,
                facility_type TEXT,
                regulatory_framework TEXT,
                headcount INTEGER,
                total_exposure_hours REAL,
                total_recordable_cases INTEGER,
                lti_cases INTEGER,
                dart_cases INTEGER,
                trir_200k REAL,
                ltir_200k REAL,
                dart_rate_200k REAL,
                trifr_1m REAL,
                ltifr_1m REAL,
                training_completion_pct REAL,
                total_findings INTEGER,
                open_overdue INTEGER,
                critical_open_capas INTEGER,
                capa_on_time_pct REAL,
                avg_lag_legacy_days REAL,
                avg_lag_automated_days REAL,
                lag_reduction_pct REAL,
                compliance_score REAL,
                risk_index REAL,
                risk_tier TEXT
            );
            CREATE TABLE regional_crosswalk (
                region TEXT PRIMARY KEY,
                framework TEXT,
                native_denominator TEXT,
                native_date_format TEXT,
                native_lti_term TEXT,
                native_restricted_term TEXT,
                native_other_term TEXT,
                conversion_to_osha_200k TEXT,
                conversion_to_iso_1m TEXT,
                global_standard_mapping TEXT
            );
            """
        )

        cur.executemany(
            """INSERT INTO sites VALUES (
                :site_id, :site_name, :region, :country, :iso3, :city,
                :latitude, :longitude, :facility_type, :regulatory_framework,
                :native_denominator, :headcount
            )""",
            sites,
        )
        cur.executemany(
            """INSERT INTO standardized_monthly_metrics (
                site_id, region, period_month, period_end_date, submission_date,
                reconciliation_date, automation_phase, submission_lag_days,
                reconciliation_lag_days, total_reporting_lag_days, sla_met,
                exposure_hours, lti_cases, restricted_cases, other_recordable_cases,
                dart_cases, total_recordable_cases, lost_workdays, near_miss_count,
                training_completion_pct, trir_200k, ltir_200k, dart_rate_200k,
                severity_rate_200k, near_miss_rate_200k, trifr_1m, ltifr_1m,
                source_system, source_denominator
            ) VALUES (
                :site_id, :region, :period_month, :period_end_date, :submission_date,
                :reconciliation_date, :automation_phase, :submission_lag_days,
                :reconciliation_lag_days, :total_reporting_lag_days, :sla_met,
                :exposure_hours, :lti_cases, :restricted_cases, :other_recordable_cases,
                :dart_cases, :total_recordable_cases, :lost_workdays, :near_miss_count,
                :training_completion_pct, :trir_200k, :ltir_200k, :dart_rate_200k,
                :severity_rate_200k, :near_miss_rate_200k, :trifr_1m, :ltifr_1m,
                :source_system, :source_denominator
            )""",
            monthly,
        )
        cur.executemany(
            """INSERT INTO audit_capas VALUES (
                :audit_id, :site_id, :region, :audit_date, :audit_month, :audit_type,
                :control_domain, :regulatory_clause, :severity, :finding_summary,
                :capa_owner, :due_date, :closed_date, :status, :days_to_close, :days_overdue
            )""",
            audits,
        )
        cur.executemany(
            """INSERT INTO site_scorecard VALUES (
                :site_id, :site_name, :region, :country, :iso3, :city, :latitude,
                :longitude, :facility_type, :regulatory_framework, :headcount,
                :total_exposure_hours, :total_recordable_cases, :lti_cases, :dart_cases,
                :trir_200k, :ltir_200k, :dart_rate_200k, :trifr_1m, :ltifr_1m,
                :training_completion_pct, :total_findings, :open_overdue,
                :critical_open_capas, :capa_on_time_pct, :avg_lag_legacy_days,
                :avg_lag_automated_days, :lag_reduction_pct, :compliance_score,
                :risk_index, :risk_tier
            )""",
            scorecard,
        )
        cur.executemany(
            """INSERT INTO regional_crosswalk VALUES (
                :region, :framework, :native_denominator, :native_date_format,
                :native_lti_term, :native_restricted_term, :native_other_term,
                :conversion_to_osha_200k, :conversion_to_iso_1m, :global_standard_mapping
            )""",
            REGIONAL_CROSSWALK,
        )
        conn.commit()
    finally:
        conn.close()


def _build_global_snapshot(
    monthly: List[Dict[str, Any]],
    scorecard: List[Dict[str, Any]],
    audits: List[Dict[str, Any]],
    qa_warnings: List[str],
) -> Dict[str, Any]:
    total_hours = sum(s["total_exposure_hours"] for s in scorecard)
    total_rec = sum(s["total_recordable_cases"] for s in scorecard)
    total_lti = sum(s["lti_cases"] for s in scorecard)
    total_dart = sum(s["dart_cases"] for s in scorecard)
    total_headcount = sum(s["headcount"] for s in scorecard)

    legacy_rows = [r for r in monthly if r["automation_phase"] == "Legacy_Manual"]
    auto_rows = [r for r in monthly if r["automation_phase"] == "VBA_Automated"]
    legacy_mean_lag = round(sum(r["total_reporting_lag_days"] for r in legacy_rows) / len(legacy_rows), 2)
    auto_mean_lag = round(sum(r["total_reporting_lag_days"] for r in auto_rows) / len(auto_rows), 2)
    lag_reduction_pct = round(((legacy_mean_lag - auto_mean_lag) / legacy_mean_lag) * 100.0, 1)

    legacy_sub_lag = round(sum(r["submission_lag_days"] for r in legacy_rows) / len(legacy_rows), 2)
    legacy_rec_lag = round(sum(r["reconciliation_lag_days"] for r in legacy_rows) / len(legacy_rows), 2)
    auto_sub_lag = round(sum(r["submission_lag_days"] for r in auto_rows) / len(auto_rows), 2)
    auto_rec_lag = round(sum(r["reconciliation_lag_days"] for r in auto_rows) / len(auto_rows), 2)

    # Regional summaries
    regions = ["NA", "EMEA", "APAC", "LATAM"]
    regional_summary: List[Dict[str, Any]] = []
    for reg in regions:
        rs = [s for s in scorecard if s["region"] == reg]
        rm_leg = [r for r in legacy_rows if r["region"] == reg]
        rm_aut = [r for r in auto_rows if r["region"] == reg]
        r_hrs = sum(s["total_exposure_hours"] for s in rs)
        r_rec = sum(s["total_recordable_cases"] for s in rs)
        r_lti = sum(s["lti_cases"] for s in rs)
        r_dart = sum(s["dart_cases"] for s in rs)
        leg_lag = round(sum(r["total_reporting_lag_days"] for r in rm_leg) / len(rm_leg), 2)
        aut_lag = round(sum(r["total_reporting_lag_days"] for r in rm_aut) / len(rm_aut), 2)
        regional_summary.append({
            "region": reg,
            "site_count": len(rs),
            "headcount": sum(s["headcount"] for s in rs),
            "total_exposure_hours": round(r_hrs, 1),
            "trir_200k": compute_osha_rate(r_rec, r_hrs, OSHA_BASE_HOURS),
            "ltir_200k": compute_osha_rate(r_lti, r_hrs, OSHA_BASE_HOURS),
            "dart_rate_200k": compute_osha_rate(r_dart, r_hrs, OSHA_BASE_HOURS),
            "trifr_1m": compute_osha_rate(r_rec, r_hrs, ISO_BASE_HOURS),
            "avg_compliance_score": round(sum(s["compliance_score"] for s in rs) / len(rs), 1),
            "open_overdue_capas": sum(s["open_overdue"] for s in rs),
            "critical_open_capas": sum(s["critical_open_capas"] for s in rs),
            "avg_lag_legacy_days": leg_lag,
            "avg_lag_automated_days": aut_lag,
            "lag_reduction_pct": round(((leg_lag - aut_lag) / leg_lag) * 100.0, 1),
        })

    # Monthly trend series
    months = sorted({r["period_month"] for r in monthly})
    monthly_trends: List[Dict[str, Any]] = []
    for mo in months:
        mr = [r for r in monthly if r["period_month"] == mo]
        m_hrs = sum(r["exposure_hours"] for r in mr)
        m_rec = sum(r["total_recordable_cases"] for r in mr)
        m_lti = sum(r["lti_cases"] for r in mr)
        m_dart = sum(r["dart_cases"] for r in mr)
        monthly_trends.append({
            "period_month": mo,
            "automation_phase": mr[0]["automation_phase"],
            "trir_200k": compute_osha_rate(m_rec, m_hrs, OSHA_BASE_HOURS),
            "ltir_200k": compute_osha_rate(m_lti, m_hrs, OSHA_BASE_HOURS),
            "dart_rate_200k": compute_osha_rate(m_dart, m_hrs, OSHA_BASE_HOURS),
            "trifr_1m": compute_osha_rate(m_rec, m_hrs, ISO_BASE_HOURS),
            "avg_reporting_lag_days": round(sum(r["total_reporting_lag_days"] for r in mr) / len(mr), 2),
            "avg_submission_lag_days": round(sum(r["submission_lag_days"] for r in mr) / len(mr), 2),
            "avg_reconciliation_lag_days": round(sum(r["reconciliation_lag_days"] for r in mr) / len(mr), 2),
            "sla_met_pct": round((sum(r["sla_met"] for r in mr) / len(mr)) * 100.0, 1),
            "avg_training_pct": round(sum(r["training_completion_pct"] for r in mr) / len(mr), 1),
        })

    # Domain breakdown of audit findings
    domain_counts: Dict[str, Dict[str, int]] = defaultdict(lambda: {"total": 0, "critical": 0, "overdue": 0})
    for a in audits:
        d = domain_counts[a["control_domain"]]
        d["total"] += 1
        if a["severity"] == "Critical":
            d["critical"] += 1
        if a["status"] == "Open - Overdue":
            d["overdue"] += 1

    tier_counts = {
        tier: sum(1 for s in scorecard if s["risk_tier"] == tier)
        for tier in ("Critical", "High", "Moderate", "Low")
    }

    return {
        "generated_at": dt.datetime.now(dt.timezone.utc).isoformat(timespec="seconds"),
        "global_kpis": {
            "total_sites": len(scorecard),
            "total_countries": len({s["country"] for s in scorecard}),
            "total_regions": len(regions),
            "total_headcount": total_headcount,
            "total_exposure_hours": round(total_hours, 1),
            "global_trir_200k": compute_osha_rate(total_rec, total_hours, OSHA_BASE_HOURS),
            "global_ltir_200k": compute_osha_rate(total_lti, total_hours, OSHA_BASE_HOURS),
            "global_dart_rate_200k": compute_osha_rate(total_dart, total_hours, OSHA_BASE_HOURS),
            "global_trifr_1m": compute_osha_rate(total_rec, total_hours, ISO_BASE_HOURS),
            "avg_compliance_score": round(sum(s["compliance_score"] for s in scorecard) / len(scorecard), 1),
            "total_audits_logged": len(audits),
            "open_overdue_capas": sum(1 for a in audits if a["status"] == "Open - Overdue"),
            "critical_open_capas": sum(s["critical_open_capas"] for s in scorecard),
            "legacy_mean_lag_days": legacy_mean_lag,
            "automated_mean_lag_days": auto_mean_lag,
            "lag_reduction_pct": lag_reduction_pct,
            "legacy_lag_breakdown": {"submission": legacy_sub_lag, "reconciliation": legacy_rec_lag},
            "automated_lag_breakdown": {"submission": auto_sub_lag, "reconciliation": auto_rec_lag},
            "risk_tier_distribution": tier_counts,
            "qa_warning_count": len(qa_warnings),
        },
        "regional_summary": regional_summary,
        "monthly_trends": monthly_trends,
        "control_domains": [
            {"domain": k, **v}
            for k, v in sorted(domain_counts.items(), key=lambda kv: (-kv[1]["total"], kv[0]))
        ],
        "regional_crosswalk": REGIONAL_CROSSWALK,
        "sites": scorecard,
        "audits": audits,
    }


def run_etl() -> Dict[str, Any]:
    PROCESSED_DIR.mkdir(parents=True, exist_ok=True)
    TABLEAU_DIR.mkdir(parents=True, exist_ok=True)

    sites = _load_sites()
    monthly, qa_warnings = _ingest_regional_logs(sites)
    audits = _ingest_audits(sites)
    scorecard = _build_site_scorecard(sites, monthly, audits)
    snapshot = _build_global_snapshot(monthly, scorecard, audits, qa_warnings)

    _write_csv(PROCESSED_DIR / "standardized_monthly_metrics.csv", monthly)
    _write_csv(PROCESSED_DIR / "site_scorecard.csv", scorecard)
    _write_csv(PROCESSED_DIR / "audit_capas_enriched.csv", audits)

    # Tableau-ready normalized flat extracts
    _write_csv(TABLEAU_DIR / "site_risk_map.csv", scorecard)
    _write_csv(TABLEAU_DIR / "monthly_compliance_trends.csv", monthly)
    _write_csv(TABLEAU_DIR / "audit_lag_benchmark.csv", snapshot["monthly_trends"])
    _write_csv(TABLEAU_DIR / "regional_crosswalk.csv", REGIONAL_CROSSWALK)

    _persist_sqlite(
        PROCESSED_DIR / "compliance.db",
        list(sites.values()),
        monthly,
        audits,
        scorecard,
    )

    with (PROCESSED_DIR / "scorecard_snapshot.json").open("w", encoding="utf-8") as f:
        json.dump(snapshot, f, indent=2)

    return snapshot


if __name__ == "__main__":
    snap = run_etl()
    k = snap["global_kpis"]
    print(f"Sites standardized: {k['total_sites']} across {k['total_countries']} countries ({k['total_regions']} regions)")
    print(f"Global TRIR (200k): {k['global_trir_200k']} | LTIR: {k['global_ltir_200k']} | DART: {k['global_dart_rate_200k']} | TRIFR (1M): {k['global_trifr_1m']}")
    print(f"Avg Compliance Score: {k['avg_compliance_score']}/100 | Tiers: {k['risk_tier_distribution']}")
    print(f"Reporting Lag: {k['legacy_mean_lag_days']}d -> {k['automated_mean_lag_days']}d ({k['lag_reduction_pct']}% reduction)")
    print(f"QA Warnings: {k['qa_warning_count']}")
