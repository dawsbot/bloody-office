Attribute VB_Name = "CompareText"
Option Compare Text
' The same string cases under Option Compare Text.

Private Function PickCase(s As String) As String
    Select Case s
    Case "apple": PickCase = "lower"
    Case Else: PickCase = "none"
    End Select
End Function

Private Function PickRange(s As String) As String
    Select Case s
    Case "A" To "M": PickRange = "first"
    Case Else: PickRange = "second"
    End Select
End Function

Private Function DictionaryHasUpper() As Variant
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.Add "a", 1
    DictionaryHasUpper = d.Exists("A")
End Function

Private Function CollectionUpper() As Variant
    Dim c As New Collection
    c.Add 5, "key"
    CollectionUpper = c("KEY")
End Function

Public Function Case_InStrBasic() As Variant
    Case_InStrBasic = InStr("hello", "l")
End Function

Public Function Case_InStrStart() As Variant
    Case_InStrStart = InStr(4, "hello", "l")
End Function

Public Function Case_InStrMissing() As Variant
    Case_InStrMissing = InStr("hello", "z")
End Function

Public Function Case_InStrEmptyNeedle() As Variant
    Case_InStrEmptyNeedle = InStr("hello", "")
End Function

Public Function Case_InStrEmptyNeedleStart() As Variant
    Case_InStrEmptyNeedleStart = InStr(3, "hello", "")
End Function

Public Function Case_InStrEmptyHay() As Variant
    Case_InStrEmptyHay = InStr("", "a")
End Function

Public Function Case_InStrStartPast() As Variant
    Case_InStrStartPast = InStr(10, "hello", "l")
End Function

Public Function Case_InStrStartPastEmpty() As Variant
    Case_InStrStartPastEmpty = InStr(10, "hello", "")
End Function

Public Function Case_InStrZeroStart() As Variant
    Case_InStrZeroStart = InStr(0, "hello", "l")
End Function

Public Function Case_InStrNull() As Variant
    Case_InStrNull = InStr("hello", Null)
End Function

Public Function Case_InStrNullHay() As Variant
    Case_InStrNullHay = InStr(Null, "a")
End Function

Public Function Case_InStrTextMode() As Variant
    Case_InStrTextMode = InStr(1, "HELLO", "l", vbTextCompare)
End Function

Public Function Case_InStrBinaryMode() As Variant
    Case_InStrBinaryMode = InStr(1, "HELLO", "l", vbBinaryCompare)
End Function

Public Function Case_InStrNumber() As Variant
    Case_InStrNumber = InStr(12345, 3)
End Function

Public Function Case_InStrCase() As Variant
    Case_InStrCase = InStr("Hello", "h")
End Function

Public Function Case_InStrRevBasic() As Variant
    Case_InStrRevBasic = InStrRev("hello", "l")
End Function

Public Function Case_InStrRevStart() As Variant
    Case_InStrRevStart = InStrRev("hello", "l", 3)
End Function

Public Function Case_InStrRevMissing() As Variant
    Case_InStrRevMissing = InStrRev("hello", "z")
End Function

Public Function Case_InStrRevEmpty() As Variant
    Case_InStrRevEmpty = InStrRev("hello", "")
End Function

Public Function Case_InStrRevStartPast() As Variant
    Case_InStrRevStartPast = InStrRev("hello", "o", 10)
End Function

Public Function Case_InStrRevText() As Variant
    Case_InStrRevText = InStrRev("HELLO", "l", -1, vbTextCompare)
End Function

Public Function Case_ReplaceBasic() As Variant
    Case_ReplaceBasic = Replace("aXbXc", "X", "-")
End Function

Public Function Case_ReplaceCount() As Variant
    Case_ReplaceCount = Replace("aXbXc", "X", "-", 1, 1)
End Function

Public Function Case_ReplaceStart() As Variant
    Case_ReplaceStart = Replace("aXbXc", "X", "-", 3)
End Function

Public Function Case_ReplaceStartPast() As Variant
    Case_ReplaceStartPast = Replace("abc", "a", "z", 10)
End Function

Public Function Case_ReplaceEmptyFind() As Variant
    Case_ReplaceEmptyFind = Replace("abc", "", "z")
End Function

Public Function Case_ReplaceText() As Variant
    Case_ReplaceText = Replace("aXbx", "x", "-", , , vbTextCompare)
End Function

Public Function Case_ReplaceCase() As Variant
    Case_ReplaceCase = Replace("aXbx", "x", "-")
End Function

Public Function Case_ReplaceNull() As Variant
    Case_ReplaceNull = Replace(Null, "a", "b")
End Function

Public Function Case_ReplaceRemove() As Variant
    Case_ReplaceRemove = Replace("banana", "an", "")
End Function

Public Function Case_ReplaceOverlap() As Variant
    Case_ReplaceOverlap = Replace("aaaa", "aa", "b")
End Function

Public Function Case_ReplaceZeroCount() As Variant
    Case_ReplaceZeroCount = Replace("aaa", "a", "b", 1, 0)
End Function

Public Function Case_SplitBasic() As Variant
    Case_SplitBasic = Split("a,b,c", ",")
End Function

Public Function Case_SplitDefault() As Variant
    Case_SplitDefault = Split("a b  c")
End Function

Public Function Case_SplitLimit() As Variant
    Case_SplitLimit = Split("a,b,c", ",", 2)
End Function

Public Function Case_SplitEmpty() As Variant
    Case_SplitEmpty = Split("", ",")
End Function

Public Function Case_SplitNoDelim() As Variant
    Case_SplitNoDelim = Split("abc", "")
End Function

Public Function Case_SplitTrailing() As Variant
    Case_SplitTrailing = Split("a,", ",")
End Function

Public Function Case_SplitMulti() As Variant
    Case_SplitMulti = Split("a::b", "::")
End Function

Public Function Case_SplitText() As Variant
    Case_SplitText = Split("aXbxc", "x", -1, vbTextCompare)
End Function

Public Function Case_SplitType() As Variant
    Case_SplitType = TypeName(Split("a"))
End Function

Public Function Case_SplitUBoundEmpty() As Variant
    Case_SplitUBoundEmpty = UBound(Split(""))
End Function

Public Function Case_SplitNumber() As Variant
    Case_SplitNumber = Split(1.5, ".")
End Function

Public Function Case_StrCompLess() As Variant
    Case_StrCompLess = StrComp("a", "b")
End Function

Public Function Case_StrCompEqual() As Variant
    Case_StrCompEqual = StrComp("a", "a")
End Function

Public Function Case_StrCompCase() As Variant
    Case_StrCompCase = StrComp("a", "A")
End Function

Public Function Case_StrCompText() As Variant
    Case_StrCompText = StrComp("a", "A", vbTextCompare)
End Function

Public Function Case_StrCompNull() As Variant
    Case_StrCompNull = StrComp("a", Null)
End Function

Public Function Case_StrCompNumbers() As Variant
    Case_StrCompNumbers = StrComp(10, 9)
End Function

Public Function Case_StrCompEmpty() As Variant
    Case_StrCompEmpty = StrComp("", Empty)
End Function

Public Function Case_StrCompType() As Variant
    Case_StrCompType = TypeName(StrComp("a", "b"))
End Function

Public Function Case_StrCompPrefix() As Variant
    Case_StrCompPrefix = StrComp("ab", "abc")
End Function

Public Function Case_StrCompUpperLower() As Variant
    Case_StrCompUpperLower = StrComp("Z", "a")
End Function

Public Function Case_LikeStar() As Variant
    Case_LikeStar = "abc" Like "a*"
End Function

Public Function Case_LikeQuestion() As Variant
    Case_LikeQuestion = "abc" Like "a?c"
End Function

Public Function Case_LikeHash() As Variant
    Case_LikeHash = "a1c" Like "a#c"
End Function

Public Function Case_LikeHashFail() As Variant
    Case_LikeHashFail = "abc" Like "a#c"
End Function

Public Function Case_LikeList() As Variant
    Case_LikeList = "b" Like "[abc]"
End Function

Public Function Case_LikeNotList() As Variant
    Case_LikeNotList = "b" Like "[!abc]"
End Function

Public Function Case_LikeRange() As Variant
    Case_LikeRange = "m" Like "[a-z]"
End Function

Public Function Case_LikeRangeUpper() As Variant
    Case_LikeRangeUpper = "M" Like "[a-z]"
End Function

Public Function Case_LikeCase() As Variant
    Case_LikeCase = "ABC" Like "abc"
End Function

Public Function Case_LikeEmpty() As Variant
    Case_LikeEmpty = "" Like ""
End Function

Public Function Case_LikeStarEmpty() As Variant
    Case_LikeStarEmpty = "" Like "*"
End Function

Public Function Case_LikeLiteralStar() As Variant
    Case_LikeLiteralStar = "a*" Like "a[*]"
End Function

Public Function Case_LikeLiteralQuestion() As Variant
    Case_LikeLiteralQuestion = "a?" Like "a[?]"
End Function

Public Function Case_LikeLiteralHash() As Variant
    Case_LikeLiteralHash = "a#" Like "a[#]"
End Function

Public Function Case_LikeBracketOpen() As Variant
    Case_LikeBracketOpen = "a[" Like "a[[]"
End Function

Public Function Case_LikeDash() As Variant
    Case_LikeDash = "-" Like "[-a]"
End Function

Public Function Case_LikeMultiStar() As Variant
    Case_LikeMultiStar = "abcdef" Like "*c*f"
End Function

Public Function Case_LikeStarSuffix() As Variant
    Case_LikeStarSuffix = "abc" Like "*d"
End Function

Public Function Case_LikeBadPattern() As Variant
    Case_LikeBadPattern = "a" Like "[a"
End Function

Public Function Case_LikeNull() As Variant
    Case_LikeNull = "a" Like Null
End Function

Public Function Case_LikeNumber() As Variant
    Case_LikeNumber = 123 Like "1#3"
End Function

Public Function Case_LikeMultiRange() As Variant
    Case_LikeMultiRange = "5" Like "[a-c0-9]"
End Function

Public Function Case_LikeNotRange() As Variant
    Case_LikeNotRange = "x" Like "[!a-c]"
End Function

Public Function Case_LikeEmptyList() As Variant
    Case_LikeEmptyList = "a" Like "a[]"
End Function

Public Function Case_LikeDigits() As Variant
    Case_LikeDigits = "2024-01-02" Like "####-##-##"
End Function

Public Function Case_LikeExclamation() As Variant
    Case_LikeExclamation = "!" Like "!"
End Function

Public Function Case_LikeAccent() As Variant
    Case_LikeAccent = ChrW(233) Like "[a-z]"
End Function

Public Function Case_CompareStrings() As Variant
    Case_CompareStrings = "a" < "b"
End Function

Public Function Case_CompareCase() As Variant
    Case_CompareCase = "a" < "B"
End Function

Public Function Case_CompareUpper() As Variant
    Case_CompareUpper = "A" = "a"
End Function

Public Function Case_CompareLonger() As Variant
    Case_CompareLonger = "ab" > "a"
End Function

Public Function Case_CompareEmpty() As Variant
    Case_CompareEmpty = "" < "a"
End Function

Public Function Case_CompareSpaces() As Variant
    Case_CompareSpaces = "a " = "a"
End Function

Public Function Case_CompareDigits() As Variant
    Case_CompareDigits = "10" < "9"
End Function

Public Function Case_SelectText() As Variant
    Case_SelectText = PickCase("APPLE")
End Function

Public Function Case_SelectRangeText() As Variant
    Case_SelectRangeText = PickRange("m")
End Function

Public Function Case_SortOrder() As Variant
    Case_SortOrder = "a" < "B"
End Function

Public Function Case_SortOrder2() As Variant
    Case_SortOrder2 = "B" < "a"
End Function

Public Function Case_Accent() As Variant
    Case_Accent = ChrW(233) = ChrW(201)
End Function

Public Function Case_FilterText() As Variant
    Case_FilterText = Join(Filter(Array("Apple", "apricot", "Berry"), "AP"), ",")
End Function

Public Function Case_DictionaryDefault() As Variant
    Case_DictionaryDefault = DictionaryHasUpper()
End Function

Public Function Case_CollectionKeys() As Variant
    Case_CollectionKeys = CollectionUpper()
End Function
