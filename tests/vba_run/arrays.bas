Attribute VB_Name = "Arrays"
' Array declaration, bounds, ReDim, Erase, assignment and nesting.

Private Sub Execute(a() As Long, n As Long)
    ReDim a(n)
End Sub

Private Sub Execute2(b() As Long)
    ReDim b(3)
End Sub

Private Function Overflow(a() As Byte) As Variant
    a(0) = 255
    a(0) = a(0) + 1
    Overflow = a(0)
End Function

Private Function ToStrings(a() As Long) As String()
    Dim s() As String, i As Long
    ReDim s(LBound(a) To UBound(a))
    For i = LBound(a) To UBound(a): s(i) = a(i): Next
    ToStrings = s
End Function

Public Function Case_Bounds() As Variant
    Dim a(2 To 5) As Long
    Case_Bounds = LBound(a) & UBound(a)
End Function

Public Function Case_DefaultBase() As Variant
    Dim a(3)
    Case_DefaultBase = LBound(a) & UBound(a)
End Function

Public Function Case_MultiBounds() As Variant
    Dim a(1 To 2, 0 To 3, 5)
    Case_MultiBounds = UBound(a, 1) & UBound(a, 2) & UBound(a, 3) & LBound(a, 2)
End Function

Public Function Case_BoundBadDimension() As Variant
    Dim a(3)
    Case_BoundBadDimension = UBound(a, 2)
End Function

Public Function Case_BoundNotArray() As Variant
    Dim v As Variant: v = 5
    Case_BoundNotArray = UBound(v)
End Function

Public Function Case_BoundUnallocated() As Variant
    Dim a() As Long
    Case_BoundUnallocated = UBound(a)
End Function

Public Function Case_TypedDefaults() As Variant
    Dim a(1) As String, b(1) As Long, c(1) As Variant
    Case_TypedDefaults = "[" & a(0) & "]" & b(0) & TypeName(c(0))
End Function

Public Function Case_ArrayFunction() As Variant
    Dim v As Variant: v = Array(1, "two", 3#)
    Case_ArrayFunction = TypeName(v) & LBound(v) & UBound(v) & TypeName(v(2))
End Function

Public Function Case_ArrayEmpty() As Variant
    Dim v As Variant: v = Array()
    Case_ArrayEmpty = LBound(v) & "|" & UBound(v)
End Function

Public Function Case_ArrayAssignCopies() As Variant
    Dim a As Variant, b As Variant: a = Array(1, 2): b = a: b(0) = 9
    Case_ArrayAssignCopies = a(0) & b(0)
End Function

Public Function Case_TypedArrayAssign() As Variant
    Dim a() As Long, b() As Long: ReDim a(1): a(0) = 4: b = a: b(0) = 5
    Case_TypedArrayAssign = a(0) & b(0)
End Function

Public Function Case_FixedArrayAssign() As Variant
    Dim a(1) As Long, v As Variant: a(0) = 3: v = a: v(0) = 8
    Case_FixedArrayAssign = a(0) & v(0) & TypeName(v)
End Function

Public Function Case_ReDimBasic() As Variant
    Dim a() As Long: ReDim a(1 To 3): a(2) = 5
    Case_ReDimBasic = LBound(a) & UBound(a) & a(2)
End Function

Public Function Case_ReDimLoses() As Variant
    Dim a() As Long: ReDim a(2): a(1) = 5: ReDim a(3)
    Case_ReDimLoses = a(1)
End Function

Public Function Case_ReDimPreserve() As Variant
    Dim a() As Long: ReDim a(2): a(1) = 5: ReDim Preserve a(4)
    Case_ReDimPreserve = a(1) & UBound(a)
End Function

Public Function Case_ReDimPreserveShrink() As Variant
    Dim a() As Long: ReDim a(4): a(1) = 5: a(4) = 9: ReDim Preserve a(2)
    Case_ReDimPreserveShrink = a(1) & UBound(a)
End Function

Public Function Case_ReDimPreserveLastDim() As Variant
    Dim a() As Long: ReDim a(1, 1): a(1, 1) = 7: ReDim Preserve a(1, 3)
    Case_ReDimPreserveLastDim = a(1, 1) & UBound(a, 2)
End Function

Public Function Case_ReDimPreserveFirstDim() As Variant
    Dim a() As Long: ReDim a(1, 1): ReDim Preserve a(2, 1)
    Case_ReDimPreserveFirstDim = UBound(a, 1)
End Function

Public Function Case_ReDimPreserveLowerBound() As Variant
    Dim a() As Long: ReDim a(1 To 3): ReDim Preserve a(0 To 3)
    Case_ReDimPreserveLowerBound = LBound(a)
End Function

Public Function Case_ReDimVariant() As Variant
    Dim v As Variant: ReDim v(2): v(0) = "x"
    Case_ReDimVariant = TypeName(v) & v(0)
End Function

Public Function Case_ReDimFixed() As Variant
    Dim a(3) As Long, n As Long: n = 5: On Error Resume Next: Execute a, n
    Case_ReDimFixed = Err.Number
End Function

Public Function Case_ReDimNegative() As Variant
    Dim a() As Long: ReDim a(-2 To -1): a(-2) = 3
    Case_ReDimNegative = a(-2) & LBound(a)
End Function

Public Function Case_ReDimEmptyRange() As Variant
    Dim a() As Long: ReDim a(0 To -1)
    Case_ReDimEmptyRange = UBound(a)
End Function

Public Function Case_ReDimBadRange() As Variant
    Dim a() As Long: ReDim a(5 To 1)
    Case_ReDimBadRange = UBound(a)
End Function

Public Function Case_ReDimMultiData() As Variant
    Dim a() As String: ReDim a(1, 2): a(1, 2) = "z"
    Case_ReDimMultiData = a(1, 2) & UBound(a, 2)
End Function

Public Function Case_EraseDynamic() As Variant
    Dim a() As Long: ReDim a(3): Erase a: On Error Resume Next: Dim u As Long: u = UBound(a)
    Case_EraseDynamic = Err.Number
End Function

Public Function Case_EraseFixed() As Variant
    Dim a(2) As Long: a(1) = 5: Erase a
    Case_EraseFixed = a(1) & UBound(a)
End Function

Public Function Case_EraseVariant() As Variant
    Dim v As Variant: v = Array(1, 2): Erase v
    Case_EraseVariant = IsArray(v) & "|" & TypeName(v)
End Function

Public Function Case_EraseFixedStrings() As Variant
    Dim a(1) As String: a(0) = "x": Erase a
    Case_EraseFixedStrings = "[" & a(0) & "]"
End Function

Public Function Case_SubscriptOutOfRange() As Variant
    Dim a(2) As Long
    Case_SubscriptOutOfRange = a(-1)
End Function

Public Function Case_SubscriptWrongDims() As Variant
    Dim a() As Long: ReDim a(2, 2)
    Case_SubscriptWrongDims = a(1)
End Function

Public Function Case_SubscriptRounding() As Variant
    Dim a(3) As Long: a(2) = 7
    Case_SubscriptRounding = a(1.5) & a(2.5)
End Function

Public Function Case_SubscriptString() As Variant
    Dim a(3) As Long: a(2) = 7
    Case_SubscriptString = a("2")
End Function

Public Function Case_NestedArrays() As Variant
    Dim v As Variant: v = Array(Array(1, 2), Array(3, 4))
    Case_NestedArrays = v(1)(0) & UBound(v(0))
End Function

Public Function Case_NestedAssign() As Variant
    Dim v As Variant: v = Array(Array(1, 2), 5): v(0)(1) = 9
    Case_NestedAssign = v(0)(1)
End Function

Public Function Case_NestedCopy() As Variant
    Dim v As Variant, w As Variant: v = Array(Array(1, 2)): w = v: w(0)(0) = 7
    Case_NestedCopy = v(0)(0) & w(0)(0)
End Function

Public Function Case_ArrayInVariantElement() As Variant
    Dim a(1) As Variant: a(0) = Array(5, 6)
    Case_ArrayInVariantElement = a(0)(1)
End Function

Public Function Case_IsArrayChecks() As Variant
    Dim a() As Long, v As Variant
    Case_IsArrayChecks = IsArray(a) & IsArray(v) & IsArray(Array())
End Function

Public Function Case_TypeNameArrays() As Variant
    Dim a() As Long, b(1) As String, c() As Variant, d(1) As Double
    Case_TypeNameArrays = TypeName(a) & TypeName(b) & TypeName(c) & TypeName(d)
End Function

Public Function Case_VarTypeArrays() As Variant
    Dim a() As Long, b(1) As String, c(1)
    Case_VarTypeArrays = VarType(a) & "," & VarType(b) & "," & VarType(c) & "," & VarType(Array())
End Function

Public Function Case_JoinLongArray() As Variant
    Dim a(2) As Long: a(0) = 1: a(1) = 2: a(2) = 3
    Case_JoinLongArray = Join(a, "+")
End Function

Public Function Case_JoinMultiDim() As Variant
    Dim a(1, 1) As String
    Case_JoinMultiDim = Join(a, ",")
End Function

Public Function Case_SplitThenIndex() As Variant
    Dim p() As String: p = Split("x-y-z", "-")
    Case_SplitThenIndex = p(2) & UBound(p)
End Function

Public Function Case_SplitIntoVariant() As Variant
    Dim v As Variant: v = Split("1 2")
    Case_SplitIntoVariant = TypeName(v) & TypeName(v(0))
End Function

Public Function Case_ArrayOfObjects() As Variant
    Dim v As Variant: v = Array(New Collection, Nothing)
    Case_ArrayOfObjects = TypeName(v(0)) & TypeName(v(1))
End Function

Public Function Case_AssignArrayToFixed() As Variant
    Dim a(1) As Long, b() As Long: ReDim b(1): On Error Resume Next: Execute2 b
    Case_AssignArrayToFixed = "ok"
End Function

Public Function Case_ArrayBoundsLongString() As Variant
    Dim a() As Long: ReDim a("2")
    Case_ArrayBoundsLongString = UBound(a)
End Function

Public Function Case_ArrayElementType() As Variant
    Dim a(1) As Integer: a(0) = 2.5
    Case_ArrayElementType = TypeName(a(0)) & a(0)
End Function

Public Function Case_ArrayElementOverflow() As Variant
    Dim a(1) As Byte
    Case_ArrayElementOverflow = Overflow(a)
End Function

Public Function Case_ForLoopFill() As Variant
    Dim a(1 To 5) As Long, i As Long, t As Long: For i = 1 To 5: a(i) = i * i: Next: For i = 1 To 5: t = t + a(i): Next
    Case_ForLoopFill = t
End Function

Public Function Case_ArrayCompareElements() As Variant
    Dim v As Variant: v = Array(1, "1")
    Case_ArrayCompareElements = (v(0) = v(1))
End Function

Public Function Case_ReDimInLoop() As Variant
    Dim a() As Long, i As Long: For i = 0 To 4: ReDim Preserve a(i): a(i) = i: Next
    Case_ReDimInLoop = Join(ToStrings(a), ",")
End Function

Public Function Case_UBoundDimArgString() As Variant
    Dim a(1 To 2, 3 To 4) As Long
    Case_UBoundDimArgString = LBound(a, "2")
End Function

Public Function Case_LargeArray() As Variant
    Dim a() As Double: ReDim a(1 To 100000): a(100000) = 1.5
    Case_LargeArray = a(100000) + UBound(a)
End Function

Public Function Case_ArrayFromFunctionEmpty() As Variant
    Dim v As Variant: v = Split("")
    Case_ArrayFromFunctionEmpty = LBound(v) & "|" & UBound(v) & "|" & IsArray(v)
End Function

Public Function Case_ArrayWholeCompare() As Variant
    Dim a As Variant: a = Array(1)
    Case_ArrayWholeCompare = IsArray(a) = True
End Function

Public Function Case_StringArrayDefault() As Variant
    Dim a(1) As String
    Case_StringArrayDefault = IsEmpty(a(0)) & "|" & (a(0) = "")
End Function

Public Function Case_VariantArrayDefault() As Variant
    Dim a(1) As Variant
    Case_VariantArrayDefault = IsEmpty(a(0))
End Function
