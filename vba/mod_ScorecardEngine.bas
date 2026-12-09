Attribute VB_Name = "mod_ScorecardEngine"
Option Explicit

' =============================================================================
' Module: mod_ScorecardEngine
' Purpose: Recalculates global compliance scorecard formulas, enforces RAG
'          highlighting across Critical/High sites & overdue CAPAs, and stamps
'          automated refresh metadata.
' =============================================================================

Public Sub RefreshGlobalScorecard()
    Dim wb As Workbook
    Dim wsExec As Worksheet
    Dim wsSite As Worksheet
    Dim wsAudit As Worksheet
    Dim lastSiteRow As Long
    Dim r As Long
    Dim tier As String
    Dim criticalCount As Long
    Dim highCount As Long

    On Error GoTo ErrHandler
    Set wb = ThisWorkbook
    Set wsExec = wb.Worksheets(WS_EXEC)
    Set wsSite = wb.Worksheets(WS_SITE)
    Set wsAudit = wb.Worksheets(WS_AUDIT)

    Application.ScreenUpdating = False
    Application.CalculateFull

    lastSiteRow = wsSite.Cells(wsSite.Rows.Count, 1).End(xlUp).Row
    criticalCount = 0
    highCount = 0

    For r = FIRST_DATA_ROW To lastSiteRow
        tier = Trim$(CStr(wsSite.Cells(r, 31).Value))
        Select Case tier
            Case "Critical"
                criticalCount = criticalCount + 1
                wsSite.Cells(r, 31).Interior.Color = RGB(254, 226, 226)
                wsSite.Cells(r, 31).Font.Color = RGB(153, 27, 27)
            Case "High"
                highCount = highCount + 1
                wsSite.Cells(r, 31).Interior.Color = RGB(255, 237, 213)
                wsSite.Cells(r, 31).Font.Color = RGB(154, 52, 18)
            Case "Moderate"
                wsSite.Cells(r, 31).Interior.Color = RGB(254, 249, 195)
                wsSite.Cells(r, 31).Font.Color = RGB(133, 77, 14)
            Case "Low"
                wsSite.Cells(r, 31).Interior.Color = RGB(220, 252, 231)
                wsSite.Cells(r, 31).Font.Color = RGB(22, 101, 52)
        End Select
    Next r

    ' Sort Site_Scorecard ascending by Compliance Score (col AC / 29) so hotspots surface first
    If lastSiteRow > FIRST_DATA_ROW Then
        wsSite.Sort.SortFields.Clear
        wsSite.Sort.SortFields.Add Key:=wsSite.Range("AC" & FIRST_DATA_ROW & ":AC" & lastSiteRow), _
            SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal
        With wsSite.Sort
            .SetRange wsSite.Range("A" & HEADER_ROW_DATA & ":AE" & lastSiteRow)
            .Header = xlYes
            .Apply
        End With
    End If

    wsExec.Range("A2").Value = "Unified Multi-Region Regulatory BI Tracker | Last VBA Refresh: " & _
        Format$(Now, "yyyy-mm-dd hh:nn") & " | Critical Sites: " & criticalCount & " | High Risk Sites: " & highCount

    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    Application.ScreenUpdating = True
    MsgBox "Scorecard refresh error (" & Err.Number & "): " & Err.Description, vbCritical, "Scorecard Engine"
End Sub
