Attribute VB_Name = "Entry"
Option Explicit

' Collect entries with the form until the user closes it without saving.
Sub Main()
    Dim i As Long
    For i = 1 To 3
        EntryForm.Show
    Next i
    Worksheets("Entries").Range("F2").Value = "Done"
End Sub
