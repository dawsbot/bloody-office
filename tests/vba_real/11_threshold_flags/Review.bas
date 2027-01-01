Attribute VB_Name = "Review"
Option Explicit

' Ask for a limit, flag the expenses above it and optionally mark them.
Sub Main()
    Dim s As String, limit As Double, r As Long, flagged As Long, answer As VbMsgBoxResult
    Dim ws As Worksheet
    Set ws = Worksheets("Expenses")

    s = InputBox("Flag expenses above:", "Threshold", "500")
    If s = "" Then Exit Sub
    If Not IsNumeric(s) Then
        MsgBox "Not a number: " & s
        Exit Sub
    End If
    limit = CDbl(s)

    ws.Range("C1").Value = "Flag"
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        If ws.Cells(r, 2).Value > limit Then
            ws.Cells(r, 3).Value = "Review"
            flagged = flagged + 1
        Else
            ws.Cells(r, 3).Value = "OK"
        End If
    Next r

    answer = MsgBox(flagged & " expenses need review. Highlight them?", vbYesNo + vbQuestion, "Review")
    If answer = vbYes Then
        For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
            If ws.Cells(r, 3).Value = "Review" Then
                ws.Cells(r, 1).Resize(1, 3).Interior.Color = vbYellow
                ws.Cells(r, 4).Value = "Highlighted"
            End If
        Next r
    End If
    ws.Range("F1").Value = "Limit"
    ws.Range("G1").Value = limit
End Sub
