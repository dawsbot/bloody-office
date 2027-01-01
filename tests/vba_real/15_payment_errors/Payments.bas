Attribute VB_Name = "Payments"
Option Explicit

' Post payments, skipping bad rows with a note instead of stopping.
Sub Main()
    Dim ws As Worksheet, r As Long, v As Variant, amount As Double
    Dim total As Double, bad As Long, lastRow As Long

    Set ws = Worksheets("Payments")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Range("C1").Value = "Status"
    For r = 2 To lastRow
        On Error GoTo BadRow
        v = ws.Cells(r, 2).Value
        If IsEmpty(v) Then
            ws.Cells(r, 3).Value = "Blank"
        Else
            amount = CDbl(v)
            If amount < 0 Then Err.Raise 1001, "Payments", "Negative amount"
            total = total + amount
            ws.Cells(r, 3).Value = "Posted"
        End If
NextRow:
        On Error GoTo 0
    Next r
    ws.Range("E1").Value = "Total"
    ws.Range("F1").Value = total
    ws.Range("E2").Value = "Errors"
    ws.Range("F2").Value = bad
    Exit Sub

BadRow:
    bad = bad + 1
    ws.Cells(r, 3).Value = "Error " & Err.Number & ": " & Err.Description
    Resume NextRow
End Sub
