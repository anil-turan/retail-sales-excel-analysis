Attribute VB_Name = "HighlightDuplicateOrders"
Option Explicit

' Flags two distinct duplicate patterns on Raw_Data with a yellow fill on
' column A (order_id):
'   1. Exact same order_id appearing on more than one row (a genuine
'      duplicate submission).
'   2. Same customer_name_raw + product_id + branch_code_raw + quantity_raw
'      + unit_price_raw combination re-entered under a *different*
'      order_id (a re-scanned receipt) — not caught by pattern 1.
'
' A multi-column composite key is awkward as a dragged-down formula; a
' Scripting.Dictionary keyed on the concatenated fields is the simpler,
' more maintainable way to express this in VBA.
Sub FlagDuplicateOrders()
    Dim ws As Worksheet
    Dim lastRow As Long, r As Long
    Dim idDict As Object, compositeDict As Object
    Dim orderId As String, compositeKey As String
    Dim dupFill As Long
    Dim flaggedCount As Long

    Set ws = ThisWorkbook.Worksheets("Raw_Data")
    lastRow = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row

    Set idDict = CreateObject("Scripting.Dictionary")
    Set compositeDict = CreateObject("Scripting.Dictionary")
    dupFill = RGB(255, 199, 206) ' matches ERROR_FILL used elsewhere in the workbook

    ' Clear any highlighting from a previous run first.
    ws.Range("A2:A" & lastRow).Interior.ColorIndex = xlColorIndexNone

    flaggedCount = 0
    For r = 2 To lastRow
        orderId = CStr(ws.Cells(r, "A").Value)
        compositeKey = ws.Cells(r, "C").Value & "|" & ws.Cells(r, "D").Value & "|" & _
                       ws.Cells(r, "F").Value & "|" & ws.Cells(r, "H").Value & "|" & _
                       ws.Cells(r, "I").Value

        If idDict.Exists(orderId) Then
            ws.Cells(r, "A").Interior.Color = dupFill
            ws.Cells(idDict(orderId), "A").Interior.Color = dupFill
            flaggedCount = flaggedCount + 1
        ElseIf compositeDict.Exists(compositeKey) Then
            ws.Cells(r, "A").Interior.Color = dupFill
            ws.Cells(compositeDict(compositeKey), "A").Interior.Color = dupFill
            flaggedCount = flaggedCount + 1
        End If

        If Not idDict.Exists(orderId) Then idDict.Add orderId, r
        If Not compositeDict.Exists(compositeKey) Then compositeDict.Add compositeKey, r
    Next r

    MsgBox flaggedCount & " duplicate row(s) flagged on Raw_Data (column A).", vbInformation
End Sub
