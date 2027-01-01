Attribute VB_Name = "Rename"
Option Explicit

' The customer renamed itself: update every sheet, then tidy a suffix with
' Range.Replace, and report how many cells changed.
Sub Main()
    Dim ws As Worksheet, c As Range, changed As Long

    For Each ws In ThisWorkbook.Worksheets
        For Each c In ws.UsedRange.Cells
            If VarType(c.Value) = vbString Then
                If InStr(1, c.Value, "Acme Corp", vbTextCompare) > 0 Then
                    c.Value = Replace(c.Value, "Acme Corp", "Acme Inc", , , vbTextCompare)
                    changed = changed + 1
                End If
            End If
        Next c
        ws.Cells.Replace What:="Ltd.", Replacement:="Limited", LookAt:=xlPart, MatchCase:=False
    Next ws

    Worksheets("Notes").Range("B1").Value = changed
    MsgBox changed & " cells updated", vbInformation, "Rename"
End Sub
