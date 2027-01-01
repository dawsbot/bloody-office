VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Receipt"
Option Explicit

Private net As Currency
Public Property Get Amount() As Currency
    Amount = net
End Property
Public Property Let Amount(ByVal value As Currency)
    net = value
End Property
