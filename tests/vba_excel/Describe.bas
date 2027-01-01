Attribute VB_Name = "Describe"
' Describe any value as TypeName:Text so desktop Excel and the Sheets
' interpreter can be compared as plain strings. Arrays list their bounds
' and elements, objects their type, dates their serial number.
Public Function D(v) As String
    Dim s As String, i As Long, j As Long, n As Long
    If IsObject(v) Then
        If v Is Nothing Then
            D = "Nothing"
        Else
            D = "Obj:" & TypeName(v)
        End If
        Exit Function
    End If
    If IsArray(v) Then
        n = Dims(v)
        If n = 1 Then
            s = "A(" & LBound(v) & " To " & UBound(v) & ")["
            For i = LBound(v) To UBound(v)
                If i > LBound(v) Then s = s & "|"
                s = s & D(v(i))
            Next
        ElseIf n = 2 Then
            s = "A(" & LBound(v, 1) & " To " & UBound(v, 1) & ", " & LBound(v, 2) & " To " & UBound(v, 2) & ")["
            For i = LBound(v, 1) To UBound(v, 1)
                For j = LBound(v, 2) To UBound(v, 2)
                    If i > LBound(v, 1) Or j > LBound(v, 2) Then s = s & "|"
                    s = s & D(v(i, j))
                Next
            Next
        Else
            s = "A" & n & "["
        End If
        D = s & "]"
        Exit Function
    End If
    If IsNull(v) Then
        D = "Null"
    ElseIf IsEmpty(v) Then
        D = "Empty"
    ElseIf IsError(v) Then
        D = CStr(v)
    ElseIf VarType(v) = vbDate Then
        D = "Date:" & CDbl(v)
    Else
        D = TypeName(v) & ":" & CStr(v)
    End If
End Function

Public Function Dims(v) As Long
    Dim n As Long, x As Long
    On Error GoTo Done
    For n = 1 To 60
        x = UBound(v, n)
    Next
Done:
    Dims = n - 1
End Function

' Run a statement list's error into text: Err.Number and Description.
Public Function E() As String
    E = "Err " & Err.Number & ": " & Err.Description
End Function
