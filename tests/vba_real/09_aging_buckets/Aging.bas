Attribute VB_Name = "Aging"
Option Explicit

' Age open invoices against a fixed statement date and total each bucket.
Function Bucket(ByVal days As Long) As String
    Select Case days
        Case Is < 0: Bucket = "Current"
        Case 0 To 30: Bucket = "0-30"
        Case 31 To 60: Bucket = "31-60"
        Case 61 To 90: Bucket = "61-90"
        Case Else: Bucket = "90+"
    End Select
End Function

Sub Main()
    Dim ws As Worksheet, sumSheet As Worksheet
    Dim asOf As Date, due As Date, r As Long, days As Long, i As Long
    Dim names As Variant, amounts(0 To 4) As Double

    names = Array("Current", "0-30", "31-60", "61-90", "90+")
    asOf = DateSerial(2024, 3, 31)
    Set ws = Worksheets("AR")
    ws.Range("D1:F1").Value = Array("Days", "Bucket", "Month")
    For r = 2 To ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
        due = ws.Cells(r, 2).Value
        days = DateDiff("d", due, asOf)
        ws.Cells(r, 4).Value = days
        ws.Cells(r, 5).Value = Bucket(days)
        ws.Cells(r, 6).Value = Format$(due, "yyyy-mm")
        For i = 0 To 4
            If names(i) = Bucket(days) Then amounts(i) = amounts(i) + ws.Cells(r, 3).Value
        Next i
    Next r

    Set sumSheet = Worksheets.Add(After:=ws)
    sumSheet.Name = "Aging"
    sumSheet.Range("A1:B1").Value = Array("Bucket", "Amount")
    For i = 0 To 4
        sumSheet.Cells(i + 2, 1).Value = names(i)
        sumSheet.Cells(i + 2, 2).Value = amounts(i)
    Next i
    sumSheet.Range("D1").Value = "As of"
    sumSheet.Range("E1").Value = asOf
    sumSheet.Range("E1").NumberFormat = "yyyy-mm-dd"
    sumSheet.Range("D2").Value = "Oldest"
    sumSheet.Range("E2").Value = WorksheetFunction.Max(ws.Range("D:D"))
End Sub
