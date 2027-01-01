Attribute VB_Name = "Tickets"
Option Explicit

' Copy the open tickets to an Open sheet, making the sheet if needed.
Sub Main()
    Dim src As Worksheet, dst As Worksheet
    Dim r As Long, out As Long, lastRow As Long

    Set src = Worksheets("Tickets")
    On Error Resume Next
    Set dst = Worksheets("Open")
    On Error GoTo 0
    If dst Is Nothing Then
        Set dst = Worksheets.Add(After:=src)
        dst.Name = "Open"
    Else
        dst.Cells.Clear
    End If

    src.Rows(1).Copy dst.Rows(1)
    out = 2
    lastRow = src.Cells(src.Rows.Count, 1).End(xlUp).Row
    For r = 2 To lastRow
        If UCase$(Trim$(src.Cells(r, 3).Value)) = "OPEN" Then
            src.Rows(r).Copy Destination:=dst.Rows(out)
            out = out + 1
        End If
    Next r
    dst.Cells(out + 1, 1).Value = "Rows: " & (out - 2)
    src.Activate
End Sub
