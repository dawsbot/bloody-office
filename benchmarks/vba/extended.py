"""Extra gate cases with independent expected values and dynamic fallbacks."""
CASES = {
    'variant': ('''Function T() As Double
Dim i As Long, total As Variant
total = 2147483600
For i = 1 To 20000
total = total + (i Mod 73)
Next
T = total
End Function''', 2147483600 + sum(i % 73 for i in range(1, 20001))),
    'polynomial': ('''Function T() As Double
Dim i As Long, total As Double
total = 1.25
For i = 17001 To 3 Step -3
total = total + ((i * i) Mod 101 - i)
Next
T = total - 0.25
End Function''', 1 + sum(i * i % 101 - i for i in range(17001, 2, -3))),
    'byref': ('''Function T() As Double
Dim i As Long, x As Long
For i = 1 To 5000
Adjust x, i
Next
T = x
End Function
Sub Adjust(ByRef x As Long, ByVal n As Long)
If n Mod 3 = 0 Then
x = x - n
Else
x = x + n
End If
End Sub''', sum(-i if i % 3 == 0 else i for i in range(1, 5001))),
    'irregular': ('''Function T() As Double
Dim i As Long, a(-25 To 25) As Long, x As Double
For i = 1 To 4000
a((i Mod 51) - 25) = i
x = x + a(((i * 11) Mod 51) - 25)
Next
T = x
End Function''', sum(max(0, i - (i - i * 11) % 51) for i in range(1, 4001))),
}
