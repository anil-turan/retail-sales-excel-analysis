Attribute VB_Name = "ExportReviewRows"
Option Explicit

' Rebuilds a "Review_Queue" sheet containing every Cleaned_Data row whose
' data_quality_flag = "REVIEW", for manual triage. Clears and rewrites the
' sheet each run rather than appending, so it's safe to re-run after every
' refresh of Raw_Data / rebuild of Cleaned_Data.
Sub ExportReviewRows()
    Dim srcWs As Worksheet, destWs As Worksheet
    Dim lastRow As Long, lastCol As Long, r As Long
    Dim destRow As Long
    Dim flagCol As Long

    Set srcWs = ThisWorkbook.Worksheets("Cleaned_Data")
    lastRow = srcWs.Cells(srcWs.Rows.Count, "A").End(xlUp).Row
    lastCol = srcWs.Cells(1, srcWs.Columns.Count).End(xlToLeft).Column

    flagCol = 0
    Dim c As Long
    For c = 1 To lastCol
        If srcWs.Cells(1, c).Value = "data_quality_flag" Then
            flagCol = c
            Exit For
        End If
    Next c
    If flagCol = 0 Then
        MsgBox "Could not find a data_quality_flag column on Cleaned_Data.", vbExclamation
        Exit Sub
    End If

    ' Recreate the destination sheet fresh each run.
    Application.DisplayAlerts = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Review_Queue").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set destWs = ThisWorkbook.Worksheets.Add(After:=srcWs)
    destWs.Name = "Review_Queue"

    srcWs.Range(srcWs.Cells(1, 1), srcWs.Cells(1, lastCol)).Copy destWs.Cells(1, 1)
    destWs.Rows(1).Font.Bold = True

    destRow = 2
    For r = 2 To lastRow
        If srcWs.Cells(r, flagCol).Value = "REVIEW" Then
            srcWs.Range(srcWs.Cells(r, 1), srcWs.Cells(r, lastCol)).Copy destWs.Cells(destRow, 1)
            destRow = destRow + 1
        End If
    Next r

    destWs.Columns.AutoFit
    MsgBox (destRow - 2) & " row(s) copied to Review_Queue.", vbInformation
End Sub
