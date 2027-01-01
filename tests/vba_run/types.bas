Attribute VB_Name = "types"
Option Explicit

Private Type Point
    X As Long
    Y As Double
End Type

Private Type Shape
    Name As String
    Code As String * 3
    Origin As Point
    Corners(1 To 3) As Point
    Values() As Long
    Tags(2) As String
    Extra As Variant
    Owner As Collection
End Type

Private Function MakePoint(ByVal x As Long, ByVal y As Double) As Point
    MakePoint.X = x
    MakePoint.Y = y
End Function

Private Sub Shift(p As Point, ByVal dx As Long)
    p.X = p.X + dx
End Sub

Private Sub BumpLong(n As Long)
    n = n + 100
End Sub

Public Function Case_TypeDefaults() As Variant
    Dim s As Shape
    Case_TypeDefaults = s.Origin.X & "|" & s.Origin.Y & "|" & Len(s.Name) & "|" & Len(s.Code) & "|" & (s.Code = String(3, Chr(0))) & "|" & IsEmpty(s.Extra) & "|" & (s.Owner Is Nothing)
End Function

Public Function Case_TypeFieldAssign() As Variant
    Dim p As Point
    p.X = 3.6
    p.Y = "2.5"
    Case_TypeFieldAssign = p.X & "|" & p.Y & "|" & TypeName(p.X) & "|" & TypeName(p.Y)
End Function

Public Function Case_TypeCopyIsIndependent() As Variant
    Dim a As Point, b As Point
    a.X = 1
    b = a
    b.X = 2
    Case_TypeCopyIsIndependent = a.X & "|" & b.X
End Function

Public Function Case_TypeNestedCopy() As Variant
    Dim a As Shape, b As Shape
    a.Origin.X = 5
    a.Corners(2).Y = 1.5
    a.Tags(1) = "t"
    b = a
    b.Origin.X = 6
    b.Corners(2).Y = 2.5
    b.Tags(1) = "u"
    Case_TypeNestedCopy = a.Origin.X & b.Origin.X & "|" & a.Corners(2).Y & "|" & b.Corners(2).Y & "|" & a.Tags(1) & b.Tags(1)
End Function

Public Function Case_TypeFixedString() As Variant
    Dim s As Shape
    s.Code = "ABCDE"
    Case_TypeFixedString = s.Code & "|" & Len(s.Code)
End Function

Public Function Case_TypeFixedStringShort() As Variant
    Dim s As Shape
    s.Code = "A"
    Case_TypeFixedStringShort = "[" & s.Code & "]" & Len(s.Code)
End Function

Public Function Case_TypeDynamicArrayMember() As Variant
    Dim s As Shape, t As Shape
    ReDim s.Values(2)
    s.Values(1) = 7
    t = s
    t.Values(1) = 8
    Case_TypeDynamicArrayMember = UBound(s.Values) & "|" & s.Values(1) & "|" & t.Values(1)
End Function

Public Function Case_TypeFunctionResult() As Variant
    Dim p As Point
    p = MakePoint(4, 0.5)
    Case_TypeFunctionResult = p.X & "|" & p.Y
End Function

Public Function Case_TypeFunctionMember() As Variant
    Case_TypeFunctionMember = MakePoint(9, 1).X
End Function

Public Function Case_TypeByRef() As Variant
    Dim p As Point
    p.X = 1
    Shift p, 10
    Case_TypeByRef = p.X
End Function

Public Function Case_TypeMemberByRef() As Variant
    Dim p As Point
    p.X = 1
    BumpLong p.X
    Case_TypeMemberByRef = p.X
End Function

Public Function Case_TypeArrayMemberByRef() As Variant
    Dim s As Shape
    s.Corners(1).X = 2
    BumpLong s.Corners(1).X
    Case_TypeArrayMemberByRef = s.Corners(1).X
End Function

Public Function Case_TypeArray() As Variant
    Dim ps(2) As Point, i As Long, total As Long
    For i = 0 To 2
        ps(i).X = i * 10
    Next
    For i = 0 To 2
        total = total + ps(i).X
    Next
    Case_TypeArray = total & "|" & ps(1).Y
End Function

Public Function Case_TypeArrayCopy() As Variant
    Dim a(1) As Point, b() As Point
    a(0).X = 1
    b = a
    b(0).X = 2
    Case_TypeArrayCopy = a(0).X & "|" & b(0).X
End Function

Public Function Case_TypeArrayElementAssign() As Variant
    Dim a(1) As Point, p As Point
    p.X = 5
    a(1) = p
    p.X = 6
    Case_TypeArrayElementAssign = a(1).X & "|" & p.X
End Function

Public Function Case_TypeRedimPreserve() As Variant
    Dim a() As Point
    ReDim a(1)
    a(1).X = 3
    ReDim Preserve a(3)
    a(3).X = 4
    Case_TypeRedimPreserve = a(1).X & "|" & a(3).X & "|" & UBound(a)
End Function

Public Function Case_TypeRedimClears() As Variant
    Dim a() As Point
    ReDim a(1)
    a(1).X = 3
    ReDim a(1)
    Case_TypeRedimClears = a(1).X
End Function

Public Function Case_TypeWith() As Variant
    Dim s As Shape
    With s
        .Name = "box"
        .Origin.X = 2
        With .Origin
            .Y = 0.25
        End With
    End With
    Case_TypeWith = s.Name & "|" & s.Origin.X & "|" & s.Origin.Y
End Function

Public Function Case_TypeVariantMember() As Variant
    Dim s As Shape
    s.Extra = Array(1, 2)
    Set s.Owner = New Collection
    s.Owner.Add "x"
    Case_TypeVariantMember = UBound(s.Extra) & "|" & s.Owner.Count
End Function

Public Function Case_TypeObjectMemberShared() As Variant
    Dim a As Shape, b As Shape
    Set a.Owner = New Collection
    b = a
    b.Owner.Add 1
    Case_TypeObjectMemberShared = a.Owner.Count & "|" & (a.Owner Is b.Owner)
End Function

Public Function Case_TypeLocalResets() As Variant
    Dim i As Long, out As String
    For i = 1 To 2
        out = out & TypeLocal(i)
    Next
    Case_TypeLocalResets = out
End Function

Private Function TypeLocal(ByVal n As Long) As String
    Dim p As Point
    TypeLocal = p.X & ","
    p.X = n
End Function

Public Function Case_TypeOverflow() As Variant
    Dim p As Point
    On Error Resume Next
    p.X = 3000000000#
    Case_TypeOverflow = Err.Number & "|" & p.X
End Function

Public Function Case_TypeLBound() As Variant
    Dim s As Shape
    Case_TypeLBound = LBound(s.Corners) & "|" & UBound(s.Corners) & "|" & UBound(s.Tags)
End Function

Public Function Case_TypeForEachArrayMember() As Variant
    Dim s As Shape, v As Variant, out As String
    s.Tags(0) = "a"
    s.Tags(2) = "c"
    For Each v In s.Tags
        out = out & "[" & v & "]"
    Next
    Case_TypeForEachArrayMember = out
End Function
