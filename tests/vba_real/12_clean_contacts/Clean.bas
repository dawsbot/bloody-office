Attribute VB_Name = "Clean"
Option Explicit

Function Digits(ByVal s As String) As String
    Dim i As Long, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then Digits = Digits & ch
    Next i
End Function

' Split messy names into first and last fullName and format phone numbers.
Sub Main()
    Dim ws As Worksheet, r As Long, fullName As String, parts() As String
    Dim comma As Long, phone As String, cleaned As Long, pos As Long

    Set ws = Worksheets("Contacts")
    ws.Range("C1:E1").Value = Array("First", "Last", "Phone")
    For r = 2 To ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
        fullName = Application.WorksheetFunction.Trim(ws.Cells(r, 1).Value)
        If Len(fullName) = 0 Then GoTo NextRow
        comma = InStr(fullName, ",")
        If comma > 0 Then fullName = Trim$(Mid$(fullName, comma + 1)) & " " & Trim$(Left$(fullName, comma - 1))
        fullName = StrConv(fullName, vbProperCase)
        pos = InStrRev(fullName, " ")
        If pos > 0 Then
            ws.Cells(r, 3).Value = Left$(fullName, pos - 1)
            ws.Cells(r, 4).Value = Mid$(fullName, pos + 1)
        Else
            ws.Cells(r, 3).Value = fullName
        End If
        phone = Digits(CStr(ws.Cells(r, 2).Value))
        If Len(phone) >= 10 Then
            phone = Left$(phone, 10)
            ws.Cells(r, 5).Value = "(" & Left$(phone, 3) & ") " & Mid$(phone, 4, 3) & "-" & Right$(phone, 4)
        Else
            ws.Cells(r, 5).Value = "Check: " & ws.Cells(r, 2).Value
        End If
        parts = Split(fullName, " ")
        ws.Cells(r, 6).Value = UBound(parts) + 1
        cleaned = cleaned + 1
NextRow:
    Next r
    ws.Range("H1").Value = "Cleaned"
    ws.Range("I1").Value = cleaned
End Sub
