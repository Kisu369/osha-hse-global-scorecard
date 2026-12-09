"""End-to-end unit and integration tests for the OSHA & HSE Global Scorecard."""

from __future__ import annotations

import csv
import json
import sqlite3
import unittest
from pathlib import Path

import openpyxl

from src.build_dashboard import build_dashboard
from src.build_excel_tracker import WORKBOOK_PATH, build_workbook
from src.etl_standardize import PROCESSED_DIR, TABLEAU_DIR, run_etl
from src.generate_data import RAW_DIR, generate_all
from src.schema import (
    GLOBAL_SITES,
    ISO_BASE_HOURS,
    OSHA_BASE_HOURS,
    compute_compliance_and_risk_score,
    compute_osha_rate,
)


class TestOshaHseScorecard(unittest.TestCase):
    @classmethod
    def setUpClass(cls) -> None:
        generate_all(seed=42)
        cls.snapshot = run_etl()
        cls.wb_path = build_workbook()
        cls.dash_path = build_dashboard()

    def test_50_plus_sites_and_four_regions(self) -> None:
        self.assertGreaterEqual(len(GLOBAL_SITES), 50)
        self.assertEqual(len(GLOBAL_SITES), 56)
        regions = {s.region for s in GLOBAL_SITES}
        self.assertEqual(regions, {"NA", "EMEA", "APAC", "LATAM"})
        # Coordinates must be valid global lat/lon
        for s in GLOBAL_SITES:
            self.assertTrue(-90.0 <= s.latitude <= 90.0)
            self.assertTrue(-180.0 <= s.longitude <= 180.0)

    def test_osha_200k_to_iso_1m_conversion_exact(self) -> None:
        trir_200k = compute_osha_rate(3, 400_000.0, OSHA_BASE_HOURS)
        trifr_1m = compute_osha_rate(3, 400_000.0, ISO_BASE_HOURS)
        self.assertAlmostEqual(trir_200k, 1.5, places=3)
        self.assertAlmostEqual(trifr_1m, 7.5, places=3)
        self.assertAlmostEqual(trifr_1m, trir_200k * 5.0, places=3)

    def test_scoring_tiers_and_boundaries(self) -> None:
        score_low, risk_low, tier_low = compute_compliance_and_risk_score(
            trir=0.4, dart_rate=0.2, capa_on_time_pct=100.0,
            critical_open_capas=0, training_pct=98.0, near_miss_rate=7.0, sla_on_time_pct=100.0,
        )
        self.assertGreaterEqual(score_low, 85.0)
        self.assertEqual(tier_low, "Low")
        self.assertAlmostEqual(score_low + risk_low, 100.0, places=1)

        # Single critical open CAPA forces at least High tier
        _, _, tier_crit_capa = compute_compliance_and_risk_score(
            trir=0.5, dart_rate=0.2, capa_on_time_pct=95.0,
            critical_open_capas=1, training_pct=95.0, near_miss_rate=6.0, sla_on_time_pct=100.0,
        )
        self.assertIn(tier_crit_capa, {"High", "Critical"})

        # Two critical open CAPAs forces Critical tier
        _, _, tier_two_crit = compute_compliance_and_risk_score(
            trir=0.5, dart_rate=0.2, capa_on_time_pct=95.0,
            critical_open_capas=2, training_pct=95.0, near_miss_rate=6.0, sla_on_time_pct=100.0,
        )
        self.assertEqual(tier_two_crit, "Critical")

    def test_etl_standardization_and_lag_reduction(self) -> None:
        kpis = self.snapshot["global_kpis"]
        self.assertEqual(kpis["total_sites"], 56)
        self.assertEqual(kpis["qa_warning_count"], 0)
        self.assertGreaterEqual(kpis["lag_reduction_pct"], 74.0)
        self.assertLess(kpis["automated_mean_lag_days"], kpis["legacy_mean_lag_days"])
        # 56 sites * 12 months = 672 monthly records
        with (PROCESSED_DIR / "standardized_monthly_metrics.csv").open("r", encoding="utf-8") as f:
            rows = list(csv.DictReader(f))
        self.assertEqual(len(rows), 672)

    def test_sqlite_and_tableau_outputs_populated(self) -> None:
        db_path = PROCESSED_DIR / "compliance.db"
        self.assertTrue(db_path.exists())
        conn = sqlite3.connect(str(db_path))
        try:
            cur = conn.cursor()
            self.assertEqual(cur.execute("SELECT COUNT(*) FROM sites").fetchone()[0], 56)
            self.assertEqual(cur.execute("SELECT COUNT(*) FROM standardized_monthly_metrics").fetchone()[0], 672)
            self.assertEqual(cur.execute("SELECT COUNT(*) FROM site_scorecard").fetchone()[0], 56)
            self.assertGreater(cur.execute("SELECT COUNT(*) FROM audit_capas").fetchone()[0], 300)
        finally:
            conn.close()

        for fname in [
            "site_risk_map.csv",
            "monthly_compliance_trends.csv",
            "audit_lag_benchmark.csv",
            "regional_crosswalk.csv",
        ]:
            p = TABLEAU_DIR / fname
            self.assertTrue(p.exists(), f"Missing Tableau extract: {p}")
            self.assertGreater(p.stat().st_size, 200)

    def test_excel_workbook_structure_and_formulas(self) -> None:
        self.assertTrue(self.wb_path.exists())
        wb = openpyxl.load_workbook(self.wb_path, data_only=False)
        expected_sheets = [
            "Executive_Scorecard",
            "Lists_Config",
            "Standardization_Crosswalk",
            "Monthly_Incident_Log",
            "Audit_CAPA_Tracker",
            "Site_Scorecard",
        ]
        self.assertEqual(wb.sheetnames, expected_sheets)

        ws_exec = wb["Executive_Scorecard"]
        self.assertTrue(str(ws_exec["A5"].value).startswith("=COUNTA("))
        self.assertTrue(str(ws_exec["I5"].value).startswith("="))
        self.assertEqual(len(ws_exec._charts), 2)

        ws_site = wb["Site_Scorecard"]
        self.assertEqual(ws_site["A5"].value is not None, True)
        self.assertTrue(str(ws_site["AC5"].value).startswith("=ROUND(MAX("))
        self.assertTrue(str(ws_site["AE5"].value).startswith("=IF("))

        ws_monthly = wb["Monthly_Incident_Log"]
        self.assertTrue(str(ws_monthly["L5"].value).startswith("=H5-F5"))
        self.assertTrue(str(ws_monthly["W5"].value).startswith("=ROUND("))

    def test_dashboard_artifacts_and_data_js_valid(self) -> None:
        self.assertTrue(self.dash_path.exists())
        data_js = (self.dash_path.parent / "data.js").read_text(encoding="utf-8")
        prefix = "window.SCORECARD_DATA = "
        self.assertTrue(data_js.startswith(prefix))
        parsed = json.loads(data_js[len(prefix):].rstrip(";\n"))
        self.assertEqual(parsed["global_kpis"]["total_sites"], 56)


if __name__ == "__main__":
    unittest.main()
