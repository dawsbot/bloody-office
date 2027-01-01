Attribute VB_Name = "Records"
Option Explicit

Public Sub InspectRecords(ByVal path As String, ByVal handle As Integer)
    Dim first As Long, second As String
    Open path For Input Access Read Shared As #handle
    Input #handle, first, second
    Line Input #handle, second
    Close #handle
End Sub

Public Sub InspectLayout(ByVal path As String, ByVal handle As Integer)
    Dim position As Long, value As Long
    Open path For Random Access Read Lock Read As #handle Len = 4
    Get #handle, position + 1, value
    Seek #handle, 1
    Get #handle, , value
    Close #handle
End Sub
