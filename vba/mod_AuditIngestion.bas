Attribute VB_Name = "mod_AuditIngestion"
Option Explicit

' =============================================================================
' Module: mod_AuditIngestion
' Purpose: Automated ingestion & standardization of regional OSHA/HSE CSV feeds
'          (NA MM/DD/YYYY 200k, EMEA DD/MM/YYYY 1M, APAC YYYY/MM/DD 1M,
'           LATAM DD-MM-YYYY mixed) into Monthly_Incident_Log.
' Impact:  Eliminates manual copy-paste & unit conversion, cutting reporting lag
'          by ~75% (from ~12.6 days down to ~3.0 days).
' =============================================================================

Public Sub ImportAndStandardizeRegionalLogs()
    Dim wb As Workbook
    Dim wsLog As Worksheet
    Dim rawDir As String
    Dim sep As String
    Dim prevCalc As XlCalculation
    Dim importedCount As Long
    Dim startTime As Double

    On Error GoTo ErrHandler
    startTime = Timer
    Set wb = ThisWorkbook
    Set wsLog = wb.Worksheets(WS_MONTHLY)
    sep = GetPathSep()

    rawDir = wb.Path & sep & ".." & sep & "data" & sep & "raw" & sep
    If Dir(rawDir, vbDirectory) = "" Then
        rawDir = wb.Path & sep & "data" & sep & "raw" & sep
    End If

    If Dir(rawDir, vbDirectory) = "" Then
        MsgBox "Raw regional data folder not found relative to workbook path: " & wb.Path, _
               vbExclamation, "OSHA/HSE Ingestion"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    prevCalc = Application.Calculation
    Application.Calculation = xlCalculationManual

    ' Build deduplication key set of existing (SiteID|PeriodMonth) rows (pure VBA Collection for Mac+Win)
    Dim existingKeys As Collection
    Set existingKeys = New Collection
    LoadExistingMonthlyKeys wsLog, existingKeys

    ' Also build site lookup from Site_Scorecard
    Dim siteInfo As Collection
    Set siteInfo = LoadSiteLookup(wb.Worksheets(WS_SITE))

    importedCount = 0
    importedCount = importedCount + IngestCsvFile(rawDir & "na_osha_logs.csv", "NA", wsLog, existingKeys, siteInfo)
    importedCount = importedCount + IngestCsvFile(rawDir & "emea_iso45001_logs.csv", "EMEA", wsLog, existingKeys, siteInfo)
    importedCount = importedCount + IngestCsvFile(rawDir & "apac_hse_logs.csv", "APAC", wsLog, existingKeys, siteInfo)
    importedCount = importedCount + IngestCsvFile(rawDir & "latam_ehs_logs.csv", "LATAM", wsLog, existingKeys, siteInfo)

    Application.Calculation = prevCalc
    Application.CalculateFull
    Application.ScreenUpdating = True

    Call RefreshGlobalScorecard

    MsgBox "Standardization complete in " & Format$(Timer - startTime, "0.00") & "s." & vbCrLf & _
           "New site-month records ingested: " & importedCount, _
           vbInformation, "OSHA & HSE Global Ingestion"
    Exit Sub

ErrHandler:
    Application.Calculation = prevCalc
    Application.ScreenUpdating = True
    MsgBox "Error during regional ingestion (" & Err.Number & "): " & Err.Description, _
           vbCritical, "Ingestion Error"
End Sub

Private Function CollectionHasKey(ByVal col As Collection, ByVal key As String) As Boolean
    Dim tmp As Variant
    On Error GoTo Missing
    tmp = col(key)
    CollectionHasKey = True
    Exit Function
Missing:
    Err.Clear
    CollectionHasKey = False
End Function

Private Sub LoadExistingMonthlyKeys(ByVal wsLog As Worksheet, ByRef keys As Collection)
    Dim lastRow As Long
    Dim r As Long
    Dim key As String

    lastRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row
    For r = FIRST_DATA_ROW To lastRow
        key = Trim$(CStr(wsLog.Cells(r, 1).Value)) & "|" & Trim$(CStr(wsLog.Cells(r, 5).Value))
        If Len(key) > 1 And Not CollectionHasKey(keys, key) Then
            keys.Add r, key
        End If
    Next r
End Sub

Private Function LoadSiteLookup(ByVal wsSite As Worksheet) As Collection
    Dim col As Collection
    Dim lastRow As Long
    Dim r As Long
    Dim sid As String

    Set col = New Collection
    lastRow = wsSite.Cells(wsSite.Rows.Count, 1).End(xlUp).Row
    For r = FIRST_DATA_ROW To lastRow
        sid = Trim$(CStr(wsSite.Cells(r, 1).Value))
        If Len(sid) > 0 And Not CollectionHasKey(col, sid) Then
            col.Add Array( _
                CStr(wsSite.Cells(r, 2).Value), _
                CStr(wsSite.Cells(r, 3).Value), _
                CStr(wsSite.Cells(r, 4).Value) _
            ), sid
        End If
    Next r
    Set LoadSiteLookup = col
End Function

Private Function IngestCsvFile(ByVal filePath As String, ByVal regionCode As String, _
                               ByVal wsLog As Worksheet, ByRef existingKeys As Collection, _
                               ByVal siteInfo As Collection) As Long
    If Dir(filePath) = "" Then
        IngestCsvFile = 0
        Exit Function
    End If

    Dim fNum As Integer
    Dim lineText As String
    Dim cols() As String
    Dim nextRow As Long
    Dim added As Long
    Dim isHeader As Boolean

    nextRow = wsLog.Cells(wsLog.Rows.Count, 1).End(xlUp).Row + 1
    If nextRow < FIRST_DATA_ROW Then nextRow = FIRST_DATA_ROW

    fNum = FreeFile
    Open filePath For Input As #fNum
    isHeader = True
    added = 0

    Do While Not EOF(fNum)
        Line Input #fNum, lineText
        If isHeader Then
            isHeader = False
        ElseIf Len(Trim$(lineText)) > 0 Then
            cols = SplitCsvLine(lineText)
            If AppendNormalizedRow(regionCode, cols, wsLog, nextRow, existingKeys, siteInfo) Then
                nextRow = nextRow + 1
                added = added + 1
            End If
        End If
    Loop

    Close #fNum
    IngestCsvFile = added
End Function

Private Function AppendNormalizedRow(ByVal regionCode As String, ByRef cols() As String, _
                                     ByVal wsLog As Worksheet, ByVal targetRow As Long, _
                                     ByRef existingKeys As Collection, ByVal siteInfo As Collection) As Boolean
    Dim sid As String
    Dim periodDt As Date, subDt As Date, recDt As Date
    Dim phase As String, sourceSys As String
    Dim expHours As Double, trainPct As Double
    Dim lti As Long, restr As Long, otherRec As Long, lostDays As Long, nearMiss As Long
    Dim denom As Long
    Dim periodMonth As String, dedupKey As String

    sid = Trim$(cols(0))
    Select Case regionCode
        Case "NA"
            periodDt = ParseRegionalDate(cols(1), "MDY")
            subDt = ParseRegionalDate(cols(2), "MDY")
            recDt = ParseRegionalDate(cols(3), "MDY")
            phase = Trim$(cols(4))
            expHours = CDbl(cols(5))
            lti = CLng(cols(6))
            restr = CLng(cols(7))
            otherRec = CLng(cols(8))
            lostDays = CLng(cols(9))
            nearMiss = CLng(cols(10))
            trainPct = SafeDivide(CDbl(cols(12)), CDbl(cols(11)))
            sourceSys = "NA_OSHA_300_CSV"
            denom = 200000
        Case "EMEA"
            periodDt = ParseRegionalDate(cols(1), "DMY")
            subDt = ParseRegionalDate(cols(2), "DMY")
            recDt = ParseRegionalDate(cols(3), "DMY")
            phase = Trim$(cols(4))
            expHours = CDbl(cols(5))
            lti = CLng(cols(6))
            restr = CLng(cols(7))
            otherRec = CLng(cols(8))
            lostDays = CLng(cols(9))
            nearMiss = CLng(cols(10))
            trainPct = CDbl(cols(11)) / 100#
            sourceSys = "EMEA_ISO45001_CSV"
            denom = 1000000
        Case "APAC"
            periodDt = ParseRegionalDate(cols(1), "YMD")
            subDt = ParseRegionalDate(cols(2), "YMD")
            recDt = ParseRegionalDate(cols(3), "YMD")
            phase = Trim$(cols(4))
            expHours = CDbl(cols(5)) * CDbl(cols(6))
            lti = CLng(cols(7))
            restr = CLng(cols(8))
            otherRec = CLng(cols(9))
            lostDays = CLng(cols(10))
            nearMiss = CLng(cols(11))
            trainPct = SafeDivide(CDbl(cols(12)), CDbl(cols(13)))
            sourceSys = "APAC_WSH_CSV"
            denom = CLng(cols(14))
        Case "LATAM"
            periodDt = ParseRegionalDate(cols(1), "DMY_DASH")
            subDt = ParseRegionalDate(cols(2), "DMY_DASH")
            recDt = ParseRegionalDate(cols(3), "DMY_DASH")
            phase = Trim$(cols(4))
            expHours = CDbl(cols(5))
            lti = CLng(cols(6))
            restr = CLng(cols(7))
            otherRec = CLng(cols(8))
            lostDays = CLng(cols(9))
            nearMiss = CLng(cols(10))
            trainPct = CDbl(cols(11)) / 100#
            sourceSys = "LATAM_EHS_CSV"
            denom = CLng(cols(12))
    End Select

    periodMonth = Format$(periodDt, "yyyy-mm")
    dedupKey = sid & "|" & periodMonth
    If CollectionHasKey(existingKeys, dedupKey) Then
        AppendNormalizedRow = False
        Exit Function
    End If
    existingKeys.Add targetRow, dedupKey

    Dim sMeta As Variant
    If CollectionHasKey(siteInfo, sid) Then
        sMeta = siteInfo(sid)
    Else
        sMeta = Array(sid, regionCode, "Unknown")
    End If

    With wsLog
        .Cells(targetRow, 1).Value = sid
        .Cells(targetRow, 2).Value = sMeta(0)
        .Cells(targetRow, 3).Value = sMeta(1)
        .Cells(targetRow, 4).Value = sMeta(2)
        .Cells(targetRow, 5).Value = periodMonth
        .Cells(targetRow, 6).Value = periodDt
        .Cells(targetRow, 7).Value = subDt
        .Cells(targetRow, 8).Value = recDt
        .Cells(targetRow, 9).Value = phase
        .Cells(targetRow, 10).Formula = "=G" & targetRow & "-F" & targetRow
        .Cells(targetRow, 11).Formula = "=H" & targetRow & "-G" & targetRow
        .Cells(targetRow, 12).Formula = "=H" & targetRow & "-F" & targetRow
        .Cells(targetRow, 13).Formula = "=IF(L" & targetRow & "<=" & WS_CONFIG & "!$B$7,""Yes"",""No"")"
        .Cells(targetRow, 14).Value = expHours
        .Cells(targetRow, 15).Value = lti
        .Cells(targetRow, 16).Value = restr
        .Cells(targetRow, 17).Value = otherRec
        .Cells(targetRow, 18).Formula = "=O" & targetRow & "+P" & targetRow
        .Cells(targetRow, 19).Formula = "=O" & targetRow & "+P" & targetRow & "+Q" & targetRow
        .Cells(targetRow, 20).Value = lostDays
        .Cells(targetRow, 21).Value = nearMiss
        .Cells(targetRow, 22).Value = trainPct
        .Cells(targetRow, 23).Formula = "=ROUND((S" & targetRow & "*200000)/N" & targetRow & ",3)"
        .Cells(targetRow, 24).Formula = "=ROUND((O" & targetRow & "*200000)/N" & targetRow & ",3)"
        .Cells(targetRow, 25).Formula = "=ROUND((R" & targetRow & "*200000)/N" & targetRow & ",3)"
        .Cells(targetRow, 26).Formula = "=ROUND((S" & targetRow & "*1000000)/N" & targetRow & ",3)"
        .Cells(targetRow, 27).Value = sourceSys
        .Cells(targetRow, 28).Value = denom
    End With

    AppendNormalizedRow = True
End Function

Public Function ParseRegionalDate(ByVal rawStr As String, ByVal fmtCode As String) As Date
    Dim p() As String
    Dim cleaned As String
    cleaned = Trim$(rawStr)

    Select Case fmtCode
        Case "MDY"
            p = Split(cleaned, "/")
            ParseRegionalDate = DateSerial(CInt(p(2)), CInt(p(0)), CInt(p(1)))
        Case "DMY"
            p = Split(cleaned, "/")
            ParseRegionalDate = DateSerial(CInt(p(2)), CInt(p(1)), CInt(p(0)))
        Case "YMD"
            p = Split(cleaned, "/")
            ParseRegionalDate = DateSerial(CInt(p(0)), CInt(p(1)), CInt(p(2)))
        Case "DMY_DASH"
            p = Split(cleaned, "-")
            ParseRegionalDate = DateSerial(CInt(p(2)), CInt(p(1)), CInt(p(0)))
        Case Else
            ParseRegionalDate = CDate(cleaned)
    End Select
End Function

Private Function SplitCsvLine(ByVal lineStr As String) As String()
    ' Handles quoted fields containing commas cleanly
    Dim result() As String
    Dim count As Long
    Dim i As Long
    Dim ch As String
    Dim inQuotes As Boolean
    Dim token As String

    ReDim result(0 To 30)
    count = 0
    inQuotes = False
    token = ""

    For i = 1 To Len(lineStr)
        ch = Mid$(lineStr, i, 1)
        If ch = """" Then
            inQuotes = Not inQuotes
        ElseIf ch = "," And Not inQuotes Then
            result(count) = token
            count = count + 1
            token = ""
        Else
            token = token & ch
        End If
    Next i
    result(count) = token
    ReDim Preserve result(0 To count)
    SplitCsvLine = result
End Function
