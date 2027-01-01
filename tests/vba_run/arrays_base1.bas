Attribute VB_Name = "ArraysBase1"
Option Base 1
' Option Base 1 changes default lower bounds, not Array() or Split().

Public Function Case_DimDefault() As Variant
    Dim a(3) As Long
    Case_DimDefault = LBound(a) & UBound(a)
End Function

Public Function Case_ArrayFunction() As Variant
    Dim v As Variant
    v = Array(1, 2)
    Case_ArrayFunction = LBound(v) & UBound(v)
End Function

Public Function Case_SplitStaysZero() As Variant
    Case_SplitStaysZero = LBound(Split("a b"))
End Function

Public Function Case_ReDimDefault() As Variant
    Dim a() As String
    ReDim a(2, 3)
    Case_ReDimDefault = LBound(a, 1) & LBound(a, 2) & UBound(a, 2)
End Function

Public Function Case_ExplicitZero() As Variant
    Dim a(0 To 1) As Long
    Case_ExplicitZero = LBound(a)
End Function

Public Function Case_ParamArrayBase() As Variant
    Case_ParamArrayBase = PBase(1, 2)
End Function

Private Function PBase(ParamArray xs() As Variant) As String
    PBase = LBound(xs) & UBound(xs)
End Function

Public Function Case_VBAArrayQualified() As Variant
    Dim v As Variant
    v = VBA.Array(1, 2)
    Case_VBAArrayQualified = LBound(v)
End Function
