# Importing VBA Modules into `OSHA_HSE_Global_Audit_Tracker.xlsx`

Because `.xlsx` workbooks do not carry binary VBA code (`vbaProject.bin`), all automation macros are maintained cleanly in version-controlled `.bas` and `.cls` modules in this folder.

## One-Time Import Steps (Excel Desktop — macOS or Windows)

1. Open [`output/OSHA_HSE_Global_Audit_Tracker.xlsx`](../output/OSHA_HSE_Global_Audit_Tracker.xlsx) in Microsoft Excel.
2. Open the VBA Editor:
   - **macOS:** `Option + F11` (or **Tools → Macro → Visual Basic Editor**)
   - **Windows:** `Alt + F11`
3. In the Project Explorer, right-click the workbook project → **Import File...** and import:
   - `mod_Config.bas`
   - `mod_AuditIngestion.bas`
   - `mod_ScorecardEngine.bas`
   - `mod_TableauExport.bas`
   - `mod_AutomatedAlerts.bas`
4. Open `ThisWorkbook` in Project Explorer and paste the `Workbook_Open` hook from `ThisWorkbook.cls`.
5. Save the workbook via **File → Save As → Excel Macro-Enabled Workbook (`.xlsm`)**.

## Available Macros

| Macro | Module | Purpose |
| --- | --- | --- |
| `ImportAndStandardizeRegionalLogs` | `mod_AuditIngestion` | Parses heterogeneous NA/EMEA/APAC/LATAM CSVs, normalizes date formats & 1M→200k units, deduplicates, and loads `Monthly_Incident_Log`. |
| `RefreshGlobalScorecard` | `mod_ScorecardEngine` | Recalculates site/regional KPIs, applies RAG conditional colors, and sorts lowest-compliance hotspots to the top. |
| `ExportTableauFeeds` | `mod_TableauExport` | Exports denormalized `site_risk_map_vba.csv` and `monthly_compliance_trends_vba.csv` feeds for Tableau Risk Maps. |
| `GenerateWeeklyComplianceDigest` | `mod_AutomatedAlerts` | Generates an HTML escalation digest of Critical/High-risk sites and overdue critical CAPAs. |
