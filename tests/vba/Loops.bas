Attribute VB_Name = "Loops"
Option Explicit
Public Sub InspectLoops(ByVal items As Collection)
    Dim item As Variant, i As Long
    For Each item In items
        For i = 9 To 1 Step -2
            Do
                If i = 3 Then Exit For
                Exit Do
            Loop Until i < 1
        Next i, item
    While False
    Wend
    Exit Sub
End Sub
