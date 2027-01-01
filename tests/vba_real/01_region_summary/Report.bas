Attribute VB_Name = "Report"
Option Explicit

' Total each region's sales from the Data sheet onto a new Summary sheet.
Sub Main()
    Dim src As Worksheet, dst As Worksheet
    Dim lastRow As Long, r As Long, i As Long, n As Long
    Dim found As Boolean
    Dim regions() As String, totals() As Double, counts() As Long

    Set src = Worksheets("Data")
    lastRow = src.Cells(src.Rows.Count, "A").End(xlUp).Row
    ReDim regions(1 To lastRow)
    ReDim totals(1 To lastRow)
    ReDim counts(1 To lastRow)

    For r = 2 To lastRow
        found = False
        For i = 1 To n
            If regions(i) = src.Cells(r, 1).Value Then
                totals(i) = totals(i) + src.Cells(r, 3).Value
                counts(i) = counts(i) + 1
                found = True
                Exit For
            End If
        Next i
        If Not found Then
            n = n + 1
            regions(n) = src.Cells(r, 1).Value
            totals(n) = src.Cells(r, 3).Value
            counts(n) = 1
        End If
    Next r

    Set dst = Worksheets.Add(After:=Worksheets(Worksheets.Count))
    dst.Name = "Summary"
    dst.Range("A1:D1").Value = Array("Region", "Deals", "Total", "Average")
    For i = 1 To n
        dst.Cells(i + 1, 1).Value = regions(i)
        dst.Cells(i + 1, 2).Value = counts(i)
        dst.Cells(i + 1, 3).Value = totals(i)
        dst.Cells(i + 1, 4).Value = Round(totals(i) / counts(i), 2)
    Next i
    dst.Cells(n + 2, 1).Value = "Total"
    dst.Cells(n + 2, 2).Formula = "=SUM(B2:B" & n + 1 & ")"
    dst.Cells(n + 2, 3).Formula = "=SUM(C2:C" & n + 1 & ")"
    dst.Range("C2:D" & n + 2).NumberFormat = "#,##0.00"
    dst.Rows(1).Font.Bold = True
    dst.Columns("A:D").AutoFit
End Sub
