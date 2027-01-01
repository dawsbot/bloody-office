Attribute VB_Name = "Variance"
Option Explicit

' Compare actual spending with the budget per department.
Sub Main()
    Dim ws As Worksheet, r As Long, lastRow As Long
    Dim budget As Double, actual As Double, pct As Variant

    Set ws = Worksheets("Budget")
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    ws.Range("D1:F1").Value = Array("Variance", "Var %", "Status")
    ws.Cells(lastRow + 1, 1).Value = "Total"
    ws.Cells(lastRow + 1, 2).Formula = "=SUM(B2:B" & lastRow & ")"
    ws.Cells(lastRow + 1, 3).Formula = "=SUM(C2:C" & lastRow & ")"

    For r = 2 To lastRow + 1
        budget = ws.Cells(r, 2).Value
        actual = ws.Cells(r, 3).Value
        ws.Cells(r, 4).Value = actual - budget
        If budget = 0 Then
            pct = "n/a"
        Else
            pct = (actual - budget) / budget
        End If
        ws.Cells(r, 5).Value = pct
        Select Case True
            Case VarType(pct) = vbString: ws.Cells(r, 6).Value = "No budget"
            Case pct > 0.1: ws.Cells(r, 6).Value = "Over"
            Case pct < -0.05: ws.Cells(r, 6).Value = "Under"
            Case Else: ws.Cells(r, 6).Value = "On track"
        End Select
        If ws.Cells(r, 6).Value = "Over" Then ws.Cells(r, 6).Font.Color = vbRed
    Next r
    ws.Range("B2:C" & lastRow + 1).NumberFormat = "#,##0"
    ws.Range("D2:D" & lastRow + 1).NumberFormat = "#,##0;(#,##0)"
    ws.Range("E2:E" & lastRow + 1).NumberFormat = "0.0%"
    ws.Rows(lastRow + 1).Font.Bold = True
End Sub
