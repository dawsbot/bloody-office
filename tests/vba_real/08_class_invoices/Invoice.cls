VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "Invoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Number As String
Public Customer As String
Private mQty As Collection
Private mPrice As Collection
Private mTaxRate As Double

Private Sub Class_Initialize()
    Set mQty = New Collection
    Set mPrice = New Collection
    mTaxRate = 0.08
End Sub

Public Property Get TaxRate() As Double
    TaxRate = mTaxRate
End Property

Public Property Let TaxRate(ByVal value As Double)
    If value < 0 Or value > 1 Then Err.Raise vbObjectError + 2, "Invoice", "Tax rate out of range"
    mTaxRate = value
End Property

Public Sub AddLine(ByVal qty As Double, ByVal price As Double)
    If qty <= 0 Then Err.Raise vbObjectError + 1, "Invoice", "Quantity must be positive"
    mQty.Add qty
    mPrice.Add price
End Sub

Public Property Get LineCount() As Long
    LineCount = mQty.Count
End Property

Public Property Get Subtotal() As Double
    Dim i As Long
    For i = 1 To mQty.Count
        Subtotal = Subtotal + mQty(i) * mPrice(i)
    Next i
End Property

Public Property Get Tax() As Double
    Tax = Round(Subtotal * mTaxRate, 2)
End Property

Public Property Get Total() As Double
    Total = Subtotal + Tax
End Property
