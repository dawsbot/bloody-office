Attribute VB_Name = "Top"
Option Explicit

' Read the sales block into an array, sort it by revenue and list the top 3.
Sub Main()
    Dim data As Variant, i As Long, j As Long, tmp As Variant, k As Long
    Dim top3 As Double, total As Double

    data = Range("A2:B9").Value
    For i = LBound(data, 1) To UBound(data, 1) - 1
        For j = i + 1 To UBound(data, 1)
            If data(j, 2) > data(i, 2) Then
                For k = 1 To 2
                    tmp = data(i, k)
                    data(i, k) = data(j, k)
                    data(j, k) = tmp
                Next k
            End If
        Next j
    Next i

    Range("D1:E1").Value = Array("Product", "Revenue")
    For i = 1 To 3
        Range("D1").Offset(i, 0).Value = data(i, 1)
        Range("D1").Offset(i, 1).Value = data(i, 2)
        top3 = top3 + data(i, 2)
    Next i
    total = Application.WorksheetFunction.Sum(Range("B2:B9"))
    Range("D6").Value = "Sum"
    Range("E6").Value = total
    Range("D7").Value = "Top 3 share"
    Range("E7").Value = top3 / total
    Range("E7").NumberFormat = "0.0%"
    Range("D8").Value = "Sorted rows"
    Range("E8").Value = UBound(data, 1) - LBound(data, 1) + 1
End Sub
