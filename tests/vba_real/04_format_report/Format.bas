Attribute VB_Name = "Format"
Option Explicit

' Add revenue and share columns with formulas, then format the report.
Sub Main()
    Dim ws As Worksheet, lastRow As Long
    Set ws = ActiveSheet
    lastRow = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row

    ws.Range("D1").Value = "Revenue"
    ws.Range("E1").Value = "Share"
    ws.Range("D2:D" & lastRow).Formula = "=B2*C2"
    ws.Range("E2:E" & lastRow).Formula = "=D2/SUM($D$2:$D$" & lastRow & ")"
    ws.Cells(lastRow + 2, 1).Value = "Total"
    ws.Cells(lastRow + 2, 4).Formula = "=SUM(D2:D" & lastRow & ")"

    With ws.Range("A1:E1")
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
        .HorizontalAlignment = xlCenter
    End With
    ws.Range("C2:D" & lastRow + 2).NumberFormat = "$#,##0.00"
    ws.Range("E2:E" & lastRow).NumberFormat = "0.0%"
    ws.Range("A1").CurrentRegion.Borders.LineStyle = xlContinuous
    ws.Columns("A:E").AutoFit
End Sub
