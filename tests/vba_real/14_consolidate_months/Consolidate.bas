Attribute VB_Name = "Consolidate"
Option Explicit

' Add up the monthly sheets item by item onto a Total sheet placed first.
Sub Main()
    Dim ws As Worksheet, totals As Object, r As Long, m As Long, k As Variant
    Dim arr As Variant, item As String, out As Long, grand As Double, months As New Collection
    Dim dst As Worksheet

    Set totals = CreateObject("Scripting.Dictionary")
    For Each ws In Worksheets
        m = m + 1
        months.Add ws.Name
        For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            item = ws.Cells(r, 1).Value
            If Not totals.Exists(item) Then totals.Add item, Array(0, 0, 0)
            arr = totals(item)
            arr(m - 1) = arr(m - 1) + ws.Cells(r, 2).Value
            totals(item) = arr
        Next r
    Next ws

    Set dst = Sheets.Add(Before:=Sheets(1))
    dst.Name = "Total"
    dst.Range("A1").Value = "Item"
    For m = 1 To months.Count
        dst.Cells(1, m + 1).Value = months(m)
    Next m
    dst.Cells(1, months.Count + 2).Value = "Total"
    out = 2
    For Each k In totals.Keys
        arr = totals(k)
        dst.Cells(out, 1).Value = k
        dst.Cells(out, 2).Resize(1, 3).Value = arr
        dst.Cells(out, 5).Value = arr(0) + arr(1) + arr(2)
        grand = grand + dst.Cells(out, 5).Value
        out = out + 1
    Next k
    dst.Cells(out + 1, 1).Value = "Grand total"
    dst.Cells(out + 1, 5).Value = grand
End Sub
