"""Deterministic synthetic data generator for multi-region OSHA & HSE logs.

Generates heterogeneous raw regional exports across 56 global sites (12 months:
Dec 2025 - Nov 2026) so the ETL & VBA ingestion engine can demonstrate true
cross-region regulatory standardization and ~75% reporting lag reduction.
"""

from __future__ import annotations

import calendar
import csv
import datetime as dt
import math
import random
from pathlib import Path
from typing import Dict, List, Tuple

from src.schema import GLOBAL_SITES, ISO_BASE_HOURS, OSHA_BASE_HOURS, SiteSpec


PROJECT_ROOT = Path(__file__).resolve().parent.parent
RAW_DIR = PROJECT_ROOT / "data" / "raw"

REPORTING_MONTHS: List[Tuple[int, int]] = [
    (2025, 12),
    (2026, 1),
    (2026, 2),
    (2026, 3),
    (2026, 4),
    (2026, 5),
    (2026, 6),
    (2026, 7),
    (2026, 8),
    (2026, 9),
    (2026, 10),
    (2026, 11),
]

AUDIT_CLAUSES = [
    ("Lockout/Tagout (LOTO)", "OSHA 1910.147 / ISO 45001 8.1.2"),
    ("Machine Guarding & Pinch Points", "OSHA 1910.212 / EN ISO 12100"),
    ("Hazard Communication & SDS", "OSHA 1910.1200 / GHS"),
    ("Working at Heights & Fall Protection", "OSHA 1910.28 / NR-35"),
    ("Powered Industrial Trucks (Forklifts)", "OSHA 1910.178 / HSE L117"),
    ("Electrical Safety & Arc Flash", "OSHA 1910.303 / NFPA 70E"),
    ("Emergency Egress & Fire Suppression", "OSHA 1910.37 / ISO 45001 8.2"),
    ("PPE Selection & Enforcement", "OSHA 1910.132 / EU Reg 2016/425"),
    ("Confined Space Entry Permit", "OSHA 1910.146 / NR-33"),
    ("Ergonomics & Material Handling", "NIOSH Lifting / ISO 11228"),
]

FINDING_TEMPLATES = {
    "Lockout/Tagout (LOTO)": "Missing secondary energy isolation verification tag on packaging line disconnect.",
    "Machine Guarding & Pinch Points": "Interlock bypass switch detected on palletizer access gate during shift inspection.",
    "Hazard Communication & SDS": "Unlabeled secondary solvent container and outdated SDS binder in staging bay.",
    "Working at Heights & Fall Protection": "Damaged harness webbing and uncertified anchor point on mezzanine loading dock.",
    "Powered Industrial Trucks (Forklifts)": "Incomplete daily pre-shift forklift inspection log and worn pedestrian lane striping.",
    "Electrical Safety & Arc Flash": "Blocked 36-inch clearance zone in front of 480V distribution panel.",
    "Emergency Egress & Fire Suppression": "Pallet staging partially obstructing secondary fire exit route in Zone B.",
    "PPE Selection & Enforcement": "Inconsistent cut-resistant glove compliance observed during sheet-metal handling.",
    "Confined Space Entry Permit": "Atmospheric gas monitor calibration sticker expired prior to tank cleaning.",
    "Ergonomics & Material Handling": "Manual repetitive lift exceeds 23 kg threshold without vacuum assist hoist.",
}

CAPA_OWNERS = [
    "Regional HSE Lead",
    "Site Operations Manager",
    "Maintenance & Reliability Lead",
    "EHS Compliance Specialist",
    "Plant Engineering Manager",
    "Warehouse Safety Supervisor",
]


def _poisson(rng: random.Random, lam: float) -> int:
    """Knuth algorithm for Poisson sampling without external dependencies."""
    if lam <= 0:
        return 0
    l_val = math.exp(-lam)
    k = 0
    p = 1.0
    while p > l_val:
        k += 1
        p *= rng.random()
    return k - 1


def _month_end_date(year: int, month: int) -> dt.date:
    last_day = calendar.monthrange(year, month)[1]
    return dt.date(year, month, last_day)


def _lag_days(rng: random.Random, region: str, is_automated: bool) -> Tuple[int, int]:
    """Return (submission_lag_days, reconciliation_lag_days).

    Calibrated so Legacy_Manual mean total lag is ~12.4 days and VBA_Automated
    mean total lag is ~3.1 days (75.0% reduction).
    """
    if not is_automated:
        base_sub = {"NA": 4.3, "EMEA": 5.1, "APAC": 5.9, "LATAM": 6.3}[region]
        base_rec = {"NA": 6.1, "EMEA": 7.2, "APAC": 8.5, "LATAM": 8.7}[region]
        sub = max(2, int(round(rng.gauss(base_sub, 1.1))))
        rec = max(3, int(round(rng.gauss(base_rec, 1.3))))
        return sub, rec

    base_sub = {"NA": 1.5, "EMEA": 1.8, "APAC": 2.1, "LATAM": 2.2}[region]
    base_rec = {"NA": 1.0, "EMEA": 1.1, "APAC": 1.2, "LATAM": 1.3}[region]
    sub = max(1, int(round(rng.gauss(base_sub, 0.45))))
    rec = max(1, int(round(rng.gauss(base_rec, 0.35))))
    return sub, rec


def generate_all(seed: int = 42) -> Dict[str, int]:
    """Generate all raw multi-region CSV files and return row counts."""
    rng = random.Random(seed)
    RAW_DIR.mkdir(parents=True, exist_ok=True)

    # 1. Site Master Raw
    site_master_path = RAW_DIR / "site_master_raw.csv"
    with site_master_path.open("w", newline="", encoding="utf-8") as f:
        writer = csv.writer(f)
        writer.writerow([
            "Site_ID", "Site_Name", "Region", "Country", "ISO3", "City",
            "Latitude", "Longitude", "Facility_Type", "Regulatory_Framework",
            "Native_Denominator", "Headcount", "Base_Risk_Profile",
        ])
        for s in GLOBAL_SITES:
            writer.writerow([
                s.site_id, s.site_name, s.region, s.country, s.iso3, s.city,
                f"{s.latitude:.4f}", f"{s.longitude:.4f}", s.facility_type,
                s.regulatory_framework, int(s.native_denominator), s.headcount,
                f"{s.base_risk_profile:.2f}",
            ])

    na_rows: List[List[object]] = []
    emea_rows: List[List[object]] = []
    apac_rows: List[List[object]] = []
    latam_rows: List[List[object]] = []
    audit_rows: List[List[object]] = []

    audit_counter = 1001
    reference_cutoff = dt.date(2026, 12, 5)

    for site in GLOBAL_SITES:
        # Give a handful of sites realistic systemic challenges so the risk map
        # surfaces meaningful Critical/High hotspots alongside benchmark performers.
        site_drift = rng.uniform(0.88, 1.14)

        for idx, (yr, mo) in enumerate(REPORTING_MONTHS):
            is_automated = idx >= 6  # Jun 2026 - Nov 2026
            period_end = _month_end_date(yr, mo)

            # Slight seasonal variation + modest safety maturity improvement post-automation
            seasonal = 1.08 if mo in (12, 1, 7, 8) else 0.96
            automation_maturity = 0.88 if is_automated else 1.04

            # Exposure hours ~ headcount * (162 to 178 hrs/month)
            hrs_per_emp = rng.uniform(162.0, 178.0)
            exposure_hours = round(site.headcount * hrs_per_emp, 1)

            # Incident expectation scaled per 200,000 exposure hours
            expected_trir_200k = 1.15 * site.base_risk_profile * site_drift * seasonal * automation_maturity
            expected_total_rec = (expected_trir_200k * exposure_hours) / OSHA_BASE_HOURS
            total_rec = _poisson(rng, expected_total_rec)

            # Partition total_rec into DAFW/LTI, DJTR/Restricted, Other Recordable
            dafw = 0
            djtr = 0
            other_rec = 0
            for _ in range(total_rec):
                r = rng.random()
                if r < 0.34:
                    dafw += 1
                elif r < 0.62:
                    djtr += 1
                else:
                    other_rec += 1

            lost_days = dafw * rng.randint(4, 18) + djtr * rng.randint(2, 9) if (dafw + djtr) > 0 else 0

            # Leading indicators (near misses & training)
            # Safer sites report MORE near misses (proactive safety culture)
            nm_rate_target = max(2.0, 8.5 - 2.2 * site.base_risk_profile + (1.2 if is_automated else 0.0))
            near_misses = _poisson(rng, (nm_rate_target * exposure_hours) / OSHA_BASE_HOURS)

            req_training_hrs = round(site.headcount * 2.5, 1)
            base_train_pct = 96.5 - (site.base_risk_profile - 1.0) * 14.0 + (3.5 if is_automated else -2.0)
            train_pct = round(max(62.0, min(100.0, rng.gauss(base_train_pct, 3.2))), 1)
            comp_training_hrs = round(req_training_hrs * (train_pct / 100.0), 1)

            # Reporting lag workflow timestamps
            sub_lag, rec_lag = _lag_days(rng, site.region, is_automated)
            sub_date = period_end + dt.timedelta(days=sub_lag)
            rec_date = sub_date + dt.timedelta(days=rec_lag)

            if site.region == "NA":
                phase = "VBA_Automated" if is_automated else "Legacy_Manual"
                rep_trir = round((total_rec * OSHA_BASE_HOURS) / exposure_hours, 3)
                na_rows.append([
                    site.site_id,
                    period_end.strftime("%m/%d/%Y"),
                    sub_date.strftime("%m/%d/%Y"),
                    rec_date.strftime("%m/%d/%Y"),
                    phase,
                    int(round(exposure_hours)),
                    dafw,
                    djtr,
                    other_rec,
                    lost_days,
                    near_misses,
                    req_training_hrs,
                    comp_training_hrs,
                    rep_trir,
                ])
            elif site.region == "EMEA":
                mode = "VBA_Automated" if is_automated else "Legacy_Manual"
                ltifr_1m = round((dafw * ISO_BASE_HOURS) / exposure_hours, 3)
                trifr_1m = round((total_rec * ISO_BASE_HOURS) / exposure_hours, 3)
                emea_rows.append([
                    site.site_id,
                    period_end.strftime("%d/%m/%Y"),
                    sub_date.strftime("%d/%m/%Y"),
                    rec_date.strftime("%d/%m/%Y"),
                    mode,
                    int(round(exposure_hours)),
                    dafw,
                    djtr,
                    other_rec,
                    lost_days,
                    near_misses,
                    train_pct,
                    ltifr_1m,
                    trifr_1m,
                ])
            elif site.region == "APAC":
                stage = "VBA_Automated" if is_automated else "Legacy_Manual"
                apac_rows.append([
                    site.site_id,
                    period_end.strftime("%Y/%m/%d"),
                    sub_date.strftime("%Y/%m/%d"),
                    rec_date.strftime("%Y/%m/%d"),
                    stage,
                    site.headcount,
                    round(hrs_per_emp, 2),
                    dafw,
                    djtr,
                    other_rec,
                    lost_days,
                    near_misses,
                    comp_training_hrs,
                    req_training_hrs,
                    int(ISO_BASE_HOURS),
                ])
            else:  # LATAM
                fase = "VBA_Automated" if is_automated else "Legacy_Manual"
                latam_rows.append([
                    site.site_id,
                    period_end.strftime("%d-%m-%Y"),
                    sub_date.strftime("%d-%m-%Y"),
                    rec_date.strftime("%d-%m-%Y"),
                    fase,
                    int(round(exposure_hours)),
                    dafw,
                    djtr,
                    other_rec,
                    lost_days,
                    near_misses,
                    train_pct,
                    int(site.native_denominator),
                ])

            # Generate realistic audit findings & CAPAs (~4-6 findings per site/year)
            # Higher-risk sites get audited more often and accrue more Critical/Major findings
            audit_prob = 0.28 + 0.14 * site.base_risk_profile
            if rng.random() < audit_prob:
                num_findings = rng.choices([1, 2, 3], weights=[0.55, 0.33, 0.12])[0]
                audit_day = rng.randint(5, 25)
                audit_dt = dt.date(yr, mo, min(audit_day, calendar.monthrange(yr, mo)[1]))
                audit_type = rng.choice([
                    "Scheduled Regulatory Inspection",
                    "ISO 45001 Internal Audit",
                    "Corporate HSE Walkdown",
                    "Unannounced Safety Spot-Check",
                ])
                for _ in range(num_findings):
                    topic, clause = rng.choice(AUDIT_CLAUSES)
                    if site.base_risk_profile >= 1.40:
                        sev = rng.choices(["Critical", "Major", "Minor"], weights=[0.28, 0.45, 0.27])[0]
                    elif site.base_risk_profile >= 1.10:
                        sev = rng.choices(["Critical", "Major", "Minor"], weights=[0.12, 0.43, 0.45])[0]
                    else:
                        sev = rng.choices(["Critical", "Major", "Minor"], weights=[0.04, 0.31, 0.65])[0]

                    sla_window = {"Critical": 14, "Major": 30, "Minor": 45}[sev]
                    due_dt = audit_dt + dt.timedelta(days=sla_window)

                    # Higher-risk sites have more late/overdue CAPAs; automated phase improves closure speed
                    on_time_prob = max(0.35, min(0.96, 0.94 - (site.base_risk_profile - 0.8) * 0.42 + (0.08 if is_automated else -0.05)))
                    if due_dt > reference_cutoff:
                        # Still within open window unless already closed early
                        if rng.random() < 0.35:
                            closed_dt = audit_dt + dt.timedelta(days=rng.randint(3, max(4, (reference_cutoff - audit_dt).days)))
                            status = "Closed On-Time"
                            closed_str = closed_dt.strftime("%Y-%m-%d")
                        else:
                            status = "Open - In Progress"
                            closed_str = ""
                    else:
                        if rng.random() < on_time_prob:
                            closed_dt = audit_dt + dt.timedelta(days=rng.randint(3, sla_window))
                            status = "Closed On-Time"
                            closed_str = closed_dt.strftime("%Y-%m-%d")
                        elif rng.random() < (0.45 if site.base_risk_profile >= 1.42 else 0.72):
                            late_days = rng.randint(2, 24)
                            closed_dt = min(reference_cutoff, due_dt + dt.timedelta(days=late_days))
                            status = "Closed Late"
                            closed_str = closed_dt.strftime("%Y-%m-%d")
                        else:
                            status = "Open - Overdue"
                            closed_str = ""

                    audit_rows.append([
                        f"AUD-{audit_counter}",
                        site.site_id,
                        audit_dt.strftime("%Y-%m-%d"),
                        audit_type,
                        topic,
                        clause,
                        sev,
                        FINDING_TEMPLATES[topic],
                        rng.choice(CAPA_OWNERS),
                        due_dt.strftime("%Y-%m-%d"),
                        closed_str,
                        status,
                    ])
                    audit_counter += 1

    def _write_csv(path: Path, headers: List[str], rows: List[List[object]]) -> int:
        with path.open("w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f)
            writer.writerow(headers)
            writer.writerows(rows)
        return len(rows)

    counts = {
        "site_master": len(GLOBAL_SITES),
        "na_osha_logs": _write_csv(
            RAW_DIR / "na_osha_logs.csv",
            [
                "Site_ID", "Reporting_Period_End", "Submission_Date", "Reconciliation_Date",
                "Automation_Phase", "Exposure_Hours", "DAFW_Cases", "DJTR_Cases",
                "Other_Recordable_Cases", "Days_Away_Restricted", "Near_Miss_Count",
                "Required_Training_Hrs", "Completed_Training_Hrs", "Reported_TRIR_200k",
            ],
            na_rows,
        ),
        "emea_iso45001_logs": _write_csv(
            RAW_DIR / "emea_iso45001_logs.csv",
            [
                "Facility_Code", "Period_Close_Date", "Submitted_On", "Published_On",
                "Workflow_Mode", "Exposure_Man_Hours", "LTI_Cases", "Restricted_Work_Cases",
                "Medical_Treatment_Cases", "Lost_Workdays", "Hazard_Observations",
                "Training_Completion_Pct", "Regional_LTIFR_1M", "Regional_TRIFR_1M",
            ],
            emea_rows,
        ),
        "apac_hse_logs": _write_csv(
            RAW_DIR / "apac_hse_logs.csv",
            [
                "Plant_ID", "Month_End", "Submit_Dt", "Verified_Dt", "Process_Stage",
                "Active_FTE", "Avg_Monthly_Shift_Hrs", "Lost_Time_Injuries",
                "Light_Duty_Cases", "Med_Treat_Illness", "Lost_Days",
                "Near_Miss_Reports", "HSE_Training_Hrs_Done", "HSE_Training_Hrs_Req",
                "Base_Rate_Denominator",
            ],
            apac_rows,
        ),
        "latam_ehs_logs": _write_csv(
            RAW_DIR / "latam_ehs_logs.csv",
            [
                "Codigo_Planta", "Fecha_Cierre", "Fecha_Envio", "Fecha_Validacion",
                "Fase_Reporte", "Horas_Hombre", "Casos_Incapacidad", "Trabajo_Restringido",
                "Atencion_Medica", "Dias_Perdidos", "Cuasi_Accidentes",
                "Capacitacion_Pct", "Denominador_Local",
            ],
            latam_rows,
        ),
        "audit_capa_logs": _write_csv(
            RAW_DIR / "audit_capa_logs.csv",
            [
                "Audit_ID", "Site_ID", "Audit_Date", "Audit_Type", "Control_Domain",
                "Regulatory_Clause", "Severity", "Finding_Summary", "CAPA_Owner",
                "Due_Date", "Closed_Date", "Status",
            ],
            audit_rows,
        ),
    }
    return counts


if __name__ == "__main__":
    summary = generate_all()
    for k, v in summary.items():
        print(f"{k}: {v} rows")
