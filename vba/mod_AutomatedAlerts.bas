Attribute VB_Name = "mod_AutomatedAlerts"
Option Explicit

' =============================================================================
' Module: mod_AutomatedAlerts
' Purpose: Generates an executive escalation digest of Critical/High risk sites
'          and overdue CAPAs, writing an HTML report in output/ for review.
' =============================================================================

Public Sub GenerateWeeklyComplianceDigest()
    Dim wb As Workbook
    Dim wsSite As Worksheet
    Dim wsAudit As Worksheet
    Dim sep As String
    Dim reportPath As String
    Dim fNum As Integer
    Dim lastSite As Long, lastAudit As Long
    Dim r As Long
    Dim tier As String
    Dim flaggedHtml As String
    Dim overdueHtml As String

    On Error GoTo ErrHandler
    Set wb = ThisWorkbook
    Set wsSite = wb.Worksheets(WS_SITE)
    Set wsAudit = wb.Worksheets(WS_AUDIT)
    sep = GetPathSep()

    reportPath = wb.Path & sep & "Weekly_Compliance_Escalation_Digest.html"
    lastSite = wsSite.Cells(wsSite.Rows.Count, 1).End(xlUp).Row
    lastAudit = wsAudit.Cells(wsAudit.Rows.Count, 1).End(xlUp).Row

    flaggedHtml = ""
    For r = FIRST_DATA_ROW To lastSite
        tier = Trim$(CStr(wsSite.Cells(r, 31).Value))
        If tier = "Critical" Or tier = "High" Then
            flaggedHtml = flaggedHtml & "<tr><td>" & wsSite.Cells(r, 1).Value & "</td>" & _
                "<td>" & wsSite.Cells(r, 2).Value & "</td>" & _
                "<td>" & wsSite.Cells(r, 3).Value & "</td>" & _
                "<td>" & Format$(wsSite.Cells(r, 15).Value, "0.000") & "</td>" & _
                "<td>" & wsSite.Cells(r, 22).Value & "</td>" & _
                "<td>" & Format$(wsSite.Cells(r, 29).Value, "0.0") & "</td>" & _
                "<td><b>" & tier & "</b></td></tr>" & vbCrLf
        End If
    Next r

    overdueHtml = ""
    For r = FIRST_DATA_ROW To lastAudit
        If Trim$(CStr(wsAudit.Cells(r, 15).Value)) = "Open - Overdue" And _
           Trim$(CStr(wsAudit.Cells(r, 10).Value)) = "Critical" Then
            overdueHtml = overdueHtml & "<tr><td>" & wsAudit.Cells(r, 1).Value & "</td>" & _
                "<td>" & wsAudit.Cells(r, 2).Value & "</td>" & _
                "<td>" & wsAudit.Cells(r, 8).Value & "</td>" & _
                "<td>" & wsAudit.Cells(r, 12).Value & "</td>" & _
                "<td>" & wsAudit.Cells(r, 17).Value & " days</td></tr>" & vbCrLf
        End If
    Next r

    fNum = FreeFile
    Open reportPath For Output As #fNum
    Print #fNum, "<!DOCTYPE html><html><head><meta charset='utf-8'><title>HSE Escalation Digest</title>"
    Print #fNum, "<style>body{font-family:Calibri,Arial,sans-serif;margin:24px;color:#0f172a;}table{border-collapse:collapse;width:100%;margin:12px 0;}th,td{border:1px solid #cbd5e1;padding:8px;text-align:left;font-size:13px;}th{background:#0f2744;color:#fff;}</style></head><body>"
    Print #fNum, "<h2>Global OSHA & HSE Weekly Compliance Escalation Digest</h2>"
    Print #fNum, "<p>Generated: " & Format$(Now, "yyyy-mm-dd hh:nn") & "</p>"
    Print #fNum, "<h3>Critical & High-Risk Sites Requiring Action</h3>"
    Print #fNum, "<table><tr><th>Site ID</th><th>Site Name</th><th>Region</th><th>TRIR (200k)</th><th>Overdue CAPAs</th><th>Score</th><th>Tier</th></tr>"
    Print #fNum, flaggedHtml & "</table>"
    Print #fNum, "<h3>Open Critical Overdue CAPAs</h3>"
    Print #fNum, "<table><tr><th>Audit ID</th><th>Site ID</th><th>Control Domain</th><th>Owner</th><th>Age Overdue</th></tr>"
    Print #fNum, overdueHtml & "</table></body></html>"
    Close #fNum

    MsgBox "Escalation digest generated at:" & vbCrLf & reportPath, vbInformation, "Automated Alerts"
    Exit Sub

ErrHandler:
    MsgBox "Alert generation error (" & Err.Number & "): " & Err.Description, vbCritical, "Automated Alerts"
End Sub
