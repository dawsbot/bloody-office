Attribute VB_Name = "Procedures"
' Arguments, Optional, ParamArray, named arguments, recursion, Static,
' module variables, Const and Enum.

Private mCount As Long
Public gTotal As Double
Private mArr(1 To 3) As Long
Const PI_ISH As Double = 3.14
Private Const GREETING = "hi"
Public Const BIG = 100000
Const TYPED_INT As Integer = 7
Const EXPR_CONST = BIG * 2 + 1

Public Enum Colors
    Red
    Green = 10
    Blue
    Negative = -5
    AfterNegative
End Enum

Private Enum Flags
    fA = 1
    fB = 2
    fC = fA Or fB
End Enum

Private Sub AddOne(x As Long)
    x = x + 1
End Sub

Private Sub AddOneByVal(ByVal x As Long)
    x = x + 1
End Sub

Private Sub AddOneVariant(x As Variant)
    x = x + 1
End Sub

Private Sub SetText(s As String)
    s = "changed"
End Sub

Public Function Case_ByRefDefault() As Variant
    Dim n As Long
    n = 1
    AddOne n
    Case_ByRefDefault = n
End Function

Public Function Case_ByVal() As Variant
    Dim n As Long
    n = 1
    AddOneByVal n
    Case_ByVal = n
End Function

Public Function Case_ByRefParenthesized() As Variant
    Dim n As Long
    n = 1
    AddOne (n)
    Case_ByRefParenthesized = n
End Function

Public Function Case_ByRefCall() As Variant
    Dim n As Long
    n = 1
    Call AddOne(n)
    Case_ByRefCall = n
End Function

Public Function Case_ByRefCallParens() As Variant
    Dim n As Long
    n = 1
    Call AddOne((n))
    Case_ByRefCallParens = n
End Function

Public Function Case_ByRefTypeMismatchCopies() As Variant
    Dim v As Variant
    v = 5
    AddOneVariant v
    Case_ByRefTypeMismatchCopies = v
End Function

Public Function Case_ByRefArrayElement() As Variant
    Dim a(2) As Long
    a(1) = 5
    AddOne a(1)
    Case_ByRefArrayElement = a(1)
End Function

Public Function Case_ByRefVariantArrayElement() As Variant
    Dim a As Variant
    a = Array(1, 2, 3)
    AddOneVariant a(2)
    Case_ByRefVariantArrayElement = a(2)
End Function

Public Function Case_ByRefModuleVariable() As Variant
    mCount = 10
    AddOne mCount
    Case_ByRefModuleVariable = mCount
End Function

Public Function Case_ByRefModuleArray() As Variant
    mArr(2) = 41
    AddOne mArr(2)
    Case_ByRefModuleArray = mArr(2)
End Function

Public Function Case_ByRefExpression() As Variant
    Dim n As Long
    n = 1
    AddOne n + 0
    Case_ByRefExpression = n
End Function

Public Function Case_ByRefString() As Variant
    Dim s As String
    s = "orig"
    SetText s
    Case_ByRefString = s
End Function

Public Function Case_ByRefConstant() As Variant
    Dim r As Long
    r = TYPED_INT
    AddOneVariant TYPED_INT
    Case_ByRefConstant = TYPED_INT
End Function

Private Sub Swap(a As Variant, b As Variant)
    Dim t As Variant
    t = a: a = b: b = t
End Sub

Public Function Case_SwapVariants() As Variant
    Dim x As Variant, y As Variant
    x = "one": y = 2
    Swap x, y
    Case_SwapVariants = x & "," & y
End Function

Private Sub Aliased(a As Long, b As Long)
    a = a + 1
    b = b * 10
End Sub

Public Function Case_ByRefSameVariableTwice() As Variant
    Dim n As Long
    n = 1
    Aliased n, n
    Case_ByRefSameVariableTwice = n
End Function

Private Function Opt(a As Long, Optional b As Long = 5, Optional c As Variant, Optional d As String) As String
    Opt = a & "," & b & "," & IsMissing(c) & "," & TypeName(c) & ",[" & d & "]"
End Function

Public Function Case_OptionalOmitted() As Variant
    Case_OptionalOmitted = Opt(1)
End Function

Public Function Case_OptionalGiven() As Variant
    Case_OptionalGiven = Opt(1, 2, 3, "x")
End Function

Public Function Case_OptionalSkipped() As Variant
    Case_OptionalSkipped = Opt(1, , "c")
End Function

Public Function Case_NamedArguments() As Variant
    Case_NamedArguments = Opt(d:="z", a:=9)
End Function

Public Function Case_NamedAndPositional() As Variant
    Case_NamedAndPositional = Opt(4, c:=Null)
End Function

Private Function OptVariantDefault(Optional v As Variant = 42) As Variant
    OptVariantDefault = TypeName(v) & v & IsMissing(v)
End Function

Public Function Case_OptionalVariantDefault() As Variant
    Case_OptionalVariantDefault = OptVariantDefault()
End Function

Private Function PassMissing(Optional v As Variant) As Variant
    PassMissing = OptInner(v)
End Function

Private Function OptInner(Optional w As Variant) As Variant
    OptInner = IsMissing(w)
End Function

Public Function Case_MissingPassedOn() As Variant
    Case_MissingPassedOn = PassMissing()
End Function

Public Function Case_MissingTypeName() As Variant
    Case_MissingTypeName = MissingInfo()
End Function

Private Function MissingInfo(Optional v As Variant) As Variant
    MissingInfo = TypeName(v) & VarType(v) & IsError(v)
End Function

Private Function Total(ParamArray xs() As Variant) As Variant
    Dim v As Variant, t As Double
    For Each v In xs
        t = t + v
    Next
    Total = t & "|" & LBound(xs) & "|" & UBound(xs)
End Function

Public Function Case_ParamArrayValues() As Variant
    Case_ParamArrayValues = Total(1, 2, 3.5)
End Function

Public Function Case_ParamArrayNone() As Variant
    Case_ParamArrayNone = Total()
End Function

Private Function Head(first As String, ParamArray rest() As Variant) As Variant
    Head = first & ":" & (UBound(rest) - LBound(rest) + 1)
End Function

Public Function Case_ParamArrayAfterFixed() As Variant
    Case_ParamArrayAfterFixed = Head("a", 1, 2) & " " & Head("b")
End Function

Private Sub BumpAll(ParamArray xs() As Variant)
    Dim i As Long
    For i = LBound(xs) To UBound(xs)
        xs(i) = xs(i) + 1
    Next
End Sub

Public Function Case_ParamArrayByRef() As Variant
    Dim a As Long, b As Long
    a = 1: b = 2
    BumpAll a, b
    Case_ParamArrayByRef = a & "," & b
End Function

Private Function Fact(n As Long) As Double
    If n <= 1 Then Fact = 1 Else Fact = n * Fact(n - 1)
End Function

Public Function Case_Recursion() As Variant
    Case_Recursion = Fact(20)
End Function

Private Function Fib(n As Long) As Long
    If n < 2 Then
        Fib = n
    Else
        Fib = Fib(n - 1) + Fib(n - 2)
    End If
End Function

Public Function Case_RecursionFib() As Variant
    Case_RecursionFib = Fib(20)
End Function

Private Function Depth(n As Long) As Long
    Dim localCopy As Long
    localCopy = n
    If n > 0 Then Depth = Depth(n - 1)
    Depth = Depth + localCopy
End Function

Public Function Case_RecursionLocals() As Variant
    Case_RecursionLocals = Depth(10)
End Function

Private Function Tick() As Long
    Static n As Long
    n = n + 1
    Tick = n
End Function

Public Function Case_StaticLocal() As Variant
    Dim a As Long
    a = Tick() + Tick()
    Case_StaticLocal = a & "|" & (Tick() > 2)
End Function

Private Static Function AllStatic() As String
    Dim k As Long, s As String
    k = k + 1
    s = s & k
    AllStatic = s
End Function

Public Function Case_StaticProcedure() As Variant
    Dim r As String
    r = AllStatic()
    r = AllStatic()
    Case_StaticProcedure = r
End Function

Private Function StaticArray() As Long
    Static a(1 To 2) As Long
    a(1) = a(1) + 5
    StaticArray = a(1)
End Function

Public Function Case_StaticArray() As Variant
    Dim x As Long
    x = StaticArray()
    Case_StaticArray = StaticArray() - x
End Function

Public Function Case_ModuleVariable() As Variant
    gTotal = 1.5
    AddToTotal 2
    Case_ModuleVariable = gTotal
End Function

Private Sub AddToTotal(x As Double)
    gTotal = gTotal + x
End Sub

Public Function Case_ModuleQualified() As Variant
    Procedures.gTotal = 7
    Case_ModuleQualified = Procedures.gTotal + Procedures.Twice(2)
End Function

Public Function Twice(x As Long) As Long
    Twice = x * 2
End Function

Public Function Case_ConstTypes() As Variant
    Case_ConstTypes = TypeName(PI_ISH) & TypeName(GREETING) & TypeName(BIG) & TypeName(TYPED_INT) & EXPR_CONST & TypeName(EXPR_CONST)
End Function

Public Function Case_LocalConst() As Variant
    Const LOCAL_C As Long = 5
    Const DERIVED = LOCAL_C * 2
    Case_LocalConst = DERIVED & TypeName(DERIVED)
End Function

Public Function Case_EnumValues() As Variant
    Case_EnumValues = Red & "," & Green & "," & Blue & "," & Negative & "," & AfterNegative & "," & TypeName(Blue)
End Function

Public Function Case_EnumQualified() As Variant
    Case_EnumQualified = Colors.Blue + Flags.fC
End Function

Public Function Case_EnumVariable() As Variant
    Dim c As Colors
    c = Green
    c = c + 1
    Case_EnumVariable = c & TypeName(c)
End Function

Public Function Case_FunctionResultDefault() As Variant
    Case_FunctionResultDefault = TypeName(NoAssign()) & "|" & NoAssign()
End Function

Private Function NoAssign() As Long
End Function

Public Function Case_VariantFunctionDefault() As Variant
    Case_VariantFunctionDefault = IsEmpty(NoAssignVariant())
End Function

Private Function NoAssignVariant()
End Function

Public Function Case_FunctionResultAsVariable() As Variant
    Case_FunctionResultAsVariable = 1
    Case_FunctionResultAsVariable = Case_FunctionResultAsVariable + 1
End Function

Public Function Case_StringFunction() As Variant
    Case_StringFunction = TypeName(StrFunc()) & StrFunc()
End Function

Private Function StrFunc() As String
    StrFunc = 5
End Function

Public Function Case_TypedFunctionCoerces() As Variant
    Case_TypedFunctionCoerces = IntFunc()
End Function

Private Function IntFunc() As Integer
    IntFunc = 2.5
End Function

Public Function Case_TypedFunctionOverflow() As Variant
    Case_TypedFunctionOverflow = OverflowFunc()
End Function

Private Function OverflowFunc() As Byte
    OverflowFunc = 256
End Function

Public Function Case_SuffixFunction() As Variant
    Case_SuffixFunction = TypeName(Suffixed$())
End Function

Private Function Suffixed$()
    Suffixed = "s"
End Function

Public Function Case_CallFunctionAsSub() As Variant
    Dim n As Long
    n = 3
    Counted n
    Call Counted(n)
    Case_CallFunctionAsSub = n
End Function

Private Function Counted(n As Long) As Long
    n = n + 1
    Counted = n
End Function

Public Function Case_ByValArray() As Variant
    Dim a(1 To 2) As Long
    a(1) = 1
    ChangeArray a
    Case_ByValArray = a(1)
End Function

Private Sub ChangeArray(arr() As Long)
    arr(1) = 99
End Sub

Public Function Case_VariantHoldingArrayByVal() As Variant
    Dim v As Variant
    v = Array(1, 2)
    ChangeVariantByVal v
    Case_VariantHoldingArrayByVal = v(0)
End Function

Private Sub ChangeVariantByVal(ByVal w As Variant)
    w(0) = 50
End Sub

Public Function Case_VariantHoldingArrayByRef() As Variant
    Dim v As Variant
    v = Array(1, 2)
    ChangeVariantByRef v
    Case_VariantHoldingArrayByRef = v(0)
End Function

Private Sub ChangeVariantByRef(w As Variant)
    w(0) = 50
End Sub

Public Function Case_ReturnArray() As Variant
    Dim r() As Long
    r = MakeArray(3)
    Case_ReturnArray = UBound(r) & ":" & r(3)
End Function

Private Function MakeArray(n As Long) As Long()
    Dim a() As Long, i As Long
    ReDim a(1 To n)
    For i = 1 To n: a(i) = i * i: Next
    MakeArray = a
End Function

Public Function Case_IndexFunctionResult() As Variant
    Case_IndexFunctionResult = MakeVariantArray()(1)
End Function

Private Function MakeVariantArray() As Variant
    MakeVariantArray = Array("x", "y")
End Function

Public Function Case_ImplicitVariable() As Variant
    undeclared = 5
    Case_ImplicitVariable = undeclared * 2 & TypeName(neverSet)
End Function

Public Function Case_DefaultValuesByType() As Variant
    Dim b As Boolean, y As Byte, i As Integer, l As Long, s As Single, d As Double, c As Currency, t As Date, st As String, v As Variant, o As Object
    Case_DefaultValuesByType = b & y & i & l & s & d & c & "|" & t & "|" & st & "|" & TypeName(v) & TypeName(o)
End Function

Public Function Case_MultipleDimTypes() As Variant
    Dim a, b As Integer
    Case_MultipleDimTypes = TypeName(a) & TypeName(b)
End Function

Public Function Case_SuffixVariables() As Variant
    Dim a%, b&, c!, d#, e@, f$
    Case_SuffixVariables = TypeName(a) & TypeName(b) & TypeName(c) & TypeName(d) & TypeName(e) & TypeName(f)
End Function

Public Function Case_FixedString() As Variant
    Dim s As String * 5
    s = "ab"
    Case_FixedString = "[" & s & "]" & Len(s)
End Function

Public Function Case_FixedStringTruncates() As Variant
    Dim s As String * 3
    s = "abcdef"
    Case_FixedStringTruncates = s
End Function

Public Function Case_FixedStringDefault() As Variant
    Dim s As String * 2
    Case_FixedStringDefault = AscW(s) & "," & Len(s)
End Function

Public Function Case_LSetRSet() As Variant
    Dim a As String, b As String
    a = "12345": b = "12345"
    LSet a = "ab"
    RSet b = "ab"
    Case_LSetRSet = "[" & a & "][" & b & "]"
End Function

Public Function Case_MidStatement() As Variant
    Dim s As String
    s = "abcdef"
    Mid(s, 2, 3) = "XYZW"
    Case_MidStatement = s
End Function

Public Function Case_MidStatementShort() As Variant
    Dim s As String
    s = "abcdef"
    Mid(s, 5) = "XYZ"
    Case_MidStatementShort = s
End Function
