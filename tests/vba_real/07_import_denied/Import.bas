Attribute VB_Name = "Import"
Option Explicit

' Import a price list from a CSV file, logging failures instead of stopping.
' Sheets runs macros without file access unless the Trust Center allows it,
' so both file operations fail with error 70 here.
Sub Main()
    Dim f As Integer, lineText As String, r As Long, log As Worksheet
    Set log = Worksheets("Log")
    log.Range("A1").Value = "Started"

    On Error GoTo ImportFailed
    f = FreeFile
    Open "C:\Data\prices.csv" For Input As #f
    r = 2
    Do While Not EOF(f)
        Line Input #f, lineText
        Worksheets("Prices").Cells(r, 1).Value = lineText
        r = r + 1
    Loop
    Close #f
    log.Range("A2").Value = "Imported " & (r - 2) & " rows"
    Exit Sub

ImportFailed:
    log.Range("A2").Value = "Import failed"
    log.Range("B2").Value = Err.Number
    log.Range("C2").Value = Err.Source
    Resume Cleanup

Cleanup:
    On Error Resume Next
    Kill "C:\Data\prices.bak"
    log.Range("A3").Value = "Cleanup"
    log.Range("B3").Value = Err.Number
    Err.Clear
    log.Range("B4").Value = Err.Number
    On Error GoTo 0
    log.Range("A4").Value = "Finished"
End Sub
