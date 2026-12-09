Attribute VB_Name = "mod_Config"
Option Explicit

' =============================================================================
' Module: mod_Config
' Purpose: Centralized worksheet names, regulatory base constants, and SLA rules
'          for the Multi-Region OSHA & HSE Global Audit Tracker.
' =============================================================================

Public Const WS_EXEC As String = "Executive_Scorecard"
Public Const WS_SITE As String = "Site_Scorecard"
Public Const WS_MONTHLY As String = "Monthly_Incident_Log"
Public Const WS_AUDIT As String = "Audit_CAPA_Tracker"
Public Const WS_CROSSWALK As String = "Standardization_Crosswalk"
Public Const WS_CONFIG As String = "Lists_Config"

Public Const OSHA_BASE_HOURS As Double = 200000#
Public Const ISO_BASE_HOURS As Double = 1000000#
Public Const ISO_TO_OSHA_FACTOR As Double = 0.2

Public Const SLA_TARGET_LAG_DAYS As Long = 5
Public Const BENCHMARK_TRIR As Double = 1.5
Public Const BENCHMARK_DART As Double = 0.85

Public Const HEADER_ROW_DATA As Long = 4
Public Const FIRST_DATA_ROW As Long = 5

Public Function GetPathSep() As String
    GetPathSep = Application.PathSeparator
End Function

Public Function SafeDivide(ByVal numerator As Double, ByVal denominator As Double) As Double
    If denominator <= 0# Then
        SafeDivide = 0#
    Else
        SafeDivide = numerator / denominator
    End If
End Function

Public Function ComputeOshaRate(ByVal caseCount As Double, ByVal exposureHours As Double, _
                                Optional ByVal baseHours As Double = OSHA_BASE_HOURS) As Double
    If exposureHours <= 0# Then
        ComputeOshaRate = 0#
    Else
        ComputeOshaRate = WorksheetFunction.Round((caseCount * baseHours) / exposureHours, 3)
    End If
End Function
