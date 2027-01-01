Attribute VB_Name = "Invoice"
Option Explicit

Private Enum Status
    Pending = 0
    Posted = 1
End Enum

Private Type LedgerLine
    Item As String
    Amount As Currency
End Type

Public Function Total(ByRef rows() As Currency, Optional ByVal factor As Double = 1) As Currency
    Dim i As Long
    For i = LBound(rows) To UBound(rows)
        Select Case rows(i)
        Case Is < 0
            Debug.Print "Skipped", rows(i)
        Case 0 To 10
            Total = Total + rows(i)
        Case Else
            Total = Total + _
                (rows(i) * factor)
        End Select
    Next i
End Function

Public Sub Demo()
    Dim amounts(0 To 1) As Currency
    amounts(0) = 3
    amounts(1) = 12
    Debug.Print Total(amounts, 2)
End Sub
