"""Single-command orchestrator for the OSHA & HSE Global Scorecard pipeline."""

from __future__ import annotations

from src.build_dashboard import build_dashboard
from src.build_excel_tracker import build_workbook
from src.etl_standardize import run_etl
from src.generate_data import generate_all


def main() -> None:
    print("[1/4] Generating multi-region raw OSHA & HSE datasets...")
    counts = generate_all(seed=42)
    print(f"      Generated {counts['site_master']} sites across 4 regional CSV feeds + {counts['audit_capa_logs']} audit CAPAs.")

    print("[2/4] Standardizing metrics & scoring 56 sites...")
    snap = run_etl()
    k = snap["global_kpis"]
    print(f"      Global TRIR (200k): {k['global_trir_200k']} | TRIFR (1M): {k['global_trifr_1m']} | Avg Score: {k['avg_compliance_score']}/100")
    print(f"      Lag reduction: {k['legacy_mean_lag_days']}d -> {k['automated_mean_lag_days']}d (-{k['lag_reduction_pct']}%)")

    print("[3/4] Building formatted Excel Audit Tracker workbook...")
    wb_path = build_workbook()
    print(f"      Saved {wb_path}")

    print("[4/4] Building interactive Global BI Scorecard & Risk Map...")
    dash_path = build_dashboard()
    print(f"      Saved {dash_path}")


if __name__ == "__main__":
    main()
