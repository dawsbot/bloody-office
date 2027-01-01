Attribute VB_Name = "Customers"
Option Explicit

' List each customer once, ignoring case and stray spaces, with order
' counts and totals, using Scripting.Dictionary.
Sub Main()
    Dim ws As Worksheet, counts As Object, totals As Object
    Dim r As Long, lastRow As Long, key As String, k As Variant, out As Long

    Set ws = ThisWorkbook.Worksheets("Orders")
    Set counts = CreateObject("Scripting.Dictionary")
    Set totals = CreateObject("Scripting.Dictionary")
    counts.CompareMode = vbTextCompare
    totals.CompareMode = vbTextCompare

    lastRow = ws.Range("A" & ws.Rows.Count).End(xlUp).Row
    For r = 2 To lastRow
        key = Trim$(ws.Cells(r, "A").Value)
        If Len(key) > 0 Then
            If counts.Exists(key) Then
                counts(key) = counts(key) + 1
                totals(key) = totals(key) + ws.Cells(r, "B").Value
            Else
                counts.Add key, 1
                totals.Add key, ws.Cells(r, "B").Value
            End If
        End If
    Next r

    ws.Range("D1").Resize(1, 3).Value = Array("Customer", "Orders", "Total")
    out = 2
    For Each k In counts.Keys
        ws.Cells(out, "D").Value = k
        ws.Cells(out, "E").Value = counts(k)
        ws.Cells(out, "F").Value = totals(k)
        out = out + 1
    Next k
    ws.Cells(out + 1, "D").Value = "Unique"
    ws.Cells(out + 1, "E").Value = counts.Count
End Sub
