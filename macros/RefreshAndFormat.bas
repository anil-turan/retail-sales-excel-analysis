Attribute VB_Name = "RefreshAndFormat"
Option Explicit

' Refreshes every PivotCache in the workbook (so any PivotTable built per
' PivotTable_TODO's instructions picks up new New_Order_Entry / Raw_Data
' rows) and autofits Cleaned_Data's columns. Meant to be run after adding
' rows on New_Order_Entry or re-running build_workbook.py.
Sub RefreshAllPivotsAndFormat()
    Dim pc As PivotCache
    Dim ws As Worksheet
    Dim refreshedCount As Long

    refreshedCount = 0
    For Each pc In ThisWorkbook.PivotCaches
        pc.Refresh
        refreshedCount = refreshedCount + 1
    Next pc

    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets("Cleaned_Data")
    On Error GoTo 0
    If Not ws Is Nothing Then
        ws.Columns.AutoFit
    End If

    If refreshedCount = 0 Then
        MsgBox "No PivotTables found yet — build one first per PivotTable_TODO's instructions.", vbInformation
    Else
        MsgBox refreshedCount & " PivotCache(s) refreshed; Cleaned_Data columns autofit.", vbInformation
    End If
End Sub
