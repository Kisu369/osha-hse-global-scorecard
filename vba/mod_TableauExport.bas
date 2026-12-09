Attribute VB_Name = "mod_TableauExport"
Option Explicit

' =============================================================================
' Module: mod_TableauExport
' Purpose: Exports clean, denormalized CSV data feeds from Excel worksheets
'          into data/tableau/ for Tableau Desktop / Server Risk Map refresh.
' =============================================================================

Public Sub ExportTableauFeeds()
    Dim wb As Workbook
    Dim sep As String
    Dim outDir As String
    Dim siteRows As Long
    Dim monthlyRows As Long

    On Error GoTo ErrHandler
    Set wb = ThisWorkbook
    sep = GetPathSep()

    outDir = wb.Path & sep & ".." & sep & "data" & sep & "tableau" & sep
    If Dir(outDir, vbDirectory) = "" Then
        outDir = wb.Path & sep
    End If

    siteRows = ExportWorksheetToCsv(wb.Worksheets(WS_SITE), outDir & "site_risk_map_vba.csv", HEADER_ROW_DATA, 31)
    monthlyRows = ExportWorksheetToCsv(wb.Worksheets(WS_MONTHLY), outDir & "monthly_compliance_trends_vba.csv", HEADER_ROW_DATA, 28)

    MsgBox "Tableau Risk Map feeds exported successfully:" & vbCrLf & _
           "- site_risk_map_vba.csv (" & siteRows & " sites)" & vbCrLf & _
           "- monthly_compliance_trends_vba.csv (" & monthlyRows & " site-months)", _
           vbInformation, "Tableau Feed Export"
    Exit Sub

ErrHandler:
    MsgBox "Tableau export error (" & Err.Number & "): " & Err.Description, vbCritical, "Tableau Export"
End Sub

Private Function ExportWorksheetToCsv(ByVal ws As Worksheet, ByVal outPath As String, _
                                      ByVal headerRow As Long, ByVal maxCol As Long) As Long
    Dim fNum As Integer
    Dim lastRow As Long
    Dim r As Long
    Dim c As Long
    Dim rowVals() As String
    Dim rawVal As Variant

    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    fNum = FreeFile
    Open outPath For Output As #fNum

    ReDim rowVals(1 To maxCol)
    For r = headerRow To lastRow
        For c = 1 To maxCol
            rawVal = ws.Cells(r, c).Value
            If IsDate(rawVal) Then
                rowVals(c) = Format$(CDate(rawVal), "yyyy-mm-dd")
            Else
                rowVals(c) = EscapeCsvField(CStr(rawVal))
            End If
        Next c
        Print #fNum, Join(rowVals, ",")
    Next r

    Close #fNum
    ExportWorksheetToCsv = Application.Max(0, lastRow - headerRow)
End Function

Private Function EscapeCsvField(ByVal text As String) As String
    Dim clean As String
    clean = Replace(text, """", """""")
    If InStr(clean, ",") > 0 Or InStr(clean, """") > 0 Or InStr(clean, vbLf) > 0 Then
        EscapeCsvField = """" & clean & """"
    Else
        EscapeCsvField = clean
    End If
End Function
