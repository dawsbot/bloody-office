Attribute VB_Name = "Strings"
' String functions, Like and comparisons under Option Compare Binary.

Public Function Case_LenString() As Variant
    Case_LenString = Len("hello")
End Function

Public Function Case_LenEmpty() As Variant
    Dim v As Variant
    Case_LenEmpty = Len(v)
End Function

Public Function Case_LenNull() As Variant
    Dim v As Variant
    v = Null
    Case_LenNull = Len(v)
End Function

Public Function Case_LenNumber() As Variant
    Dim v As Variant
    v = 12.5
    Case_LenNumber = Len(v)
End Function

Public Function Case_LenInteger() As Variant
    Dim i As Integer
    Case_LenInteger = Len(i)
End Function

Public Function Case_LenLongVar() As Variant
    Dim v As Variant
    v = CLng(5)
    Case_LenLongVar = Len(v)
End Function

Public Function Case_LenBool() As Variant
    Dim b As Boolean
    Case_LenBool = Len(b)
End Function

Public Function Case_LenDate() As Variant
    Dim d As Date
    Case_LenDate = Len(d)
End Function

Public Function Case_LeftBasic() As Variant
    Case_LeftBasic = Left("abcdef", 3)
End Function

Public Function Case_LeftTooMany() As Variant
    Case_LeftTooMany = Left("ab", 5)
End Function

Public Function Case_LeftZero() As Variant
    Case_LeftZero = Left("ab", 0)
End Function

Public Function Case_LeftNeg() As Variant
    Case_LeftNeg = Left("ab", -1)
End Function

Public Function Case_LeftNull() As Variant
    Case_LeftNull = Left(Null, 1)
End Function

Public Function Case_LeftNumber() As Variant
    Case_LeftNumber = Left(12345, 2)
End Function

Public Function Case_RightBasic() As Variant
    Case_RightBasic = Right("abcdef", 2)
End Function

Public Function Case_RightTooMany() As Variant
    Case_RightTooMany = Right("ab", 9)
End Function

Public Function Case_MidBasic() As Variant
    Case_MidBasic = Mid("abcdef", 2, 3)
End Function

Public Function Case_MidNoLength() As Variant
    Case_MidNoLength = Mid("abcdef", 4)
End Function

Public Function Case_MidPastEnd() As Variant
    Case_MidPastEnd = Mid("abc", 5)
End Function

Public Function Case_MidZeroStart() As Variant
    Case_MidZeroStart = Mid("abc", 0)
End Function

Public Function Case_MidLongLength() As Variant
    Case_MidLongLength = Mid("abc", 2, 100)
End Function

Public Function Case_MidNull() As Variant
    Case_MidNull = Mid(Null, 1)
End Function

Public Function Case_MidZeroLength() As Variant
    Case_MidZeroLength = Mid("abc", 1, 0)
End Function

Public Function Case_MidNegLength() As Variant
    Case_MidNegLength = Mid("abc", 1, -1)
End Function

Public Function Case_MidFloatStart() As Variant
    Case_MidFloatStart = Mid("abcdef", 2.5, 2)
End Function

Public Function Case_MidStringArg() As Variant
    Case_MidStringArg = Mid("abcdef", "3")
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

Public Function Case_JoinBasic() As Variant
    Case_JoinBasic = Join(Array("a", "b", "c"), "-")
End Function

Public Function Case_JoinDefault() As Variant
    Case_JoinDefault = Join(Array("a", "b"))
End Function

Public Function Case_JoinNumbers() As Variant
    Case_JoinNumbers = Join(Array(1, 2.5, True), ",")
End Function

Public Function Case_JoinEmptyDelim() As Variant
    Case_JoinEmptyDelim = Join(Array("a", "b"), "")
End Function

Public Function Case_JoinNullElem() As Variant
    Case_JoinNullElem = Join(Array("a", Null), ",")
End Function

Public Function Case_JoinEmptyArray() As Variant
    Case_JoinEmptyArray = Join(Array(), ",")
End Function

Public Function Case_JoinEmptyElem() As Variant
    Case_JoinEmptyElem = Join(Array("a", Empty, "b"), ",")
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

Public Function Case_ChrA() As Variant
    Case_ChrA = Chr(65)
End Function

Public Function Case_ChrZero() As Variant
    Case_ChrZero = Len(Chr(0))
End Function

Public Function Case_Chr128() As Variant
    Case_Chr128 = AscW(Chr(128))
End Function

Public Function Case_Chr255() As Variant
    Case_Chr255 = AscW(Chr(255))
End Function

Public Function Case_ChrTooBig() As Variant
    Case_ChrTooBig = Chr(256)
End Function

Public Function Case_ChrNegative() As Variant
    Case_ChrNegative = Chr(-1)
End Function

Public Function Case_ChrWBig() As Variant
    Case_ChrWBig = AscW(ChrW(8364))
End Function

Public Function Case_ChrWNegative() As Variant
    Case_ChrWNegative = AscW(ChrW(-1))
End Function

Public Function Case_ChrFloat() As Variant
    Case_ChrFloat = Chr(65.6)
End Function

Public Function Case_ChrString() As Variant
    Case_ChrString = Chr("66")
End Function

Public Function Case_AscBasic() As Variant
    Case_AscBasic = Asc("a")
End Function

Public Function Case_AscFirst() As Variant
    Case_AscFirst = Asc("abc")
End Function

Public Function Case_AscEmpty() As Variant
    Case_AscEmpty = Asc("")
End Function

Public Function Case_AscEuro() As Variant
    Case_AscEuro = Asc(ChrW(8364))
End Function

Public Function Case_AscWEuro() As Variant
    Case_AscWEuro = AscW(ChrW(8364))
End Function

Public Function Case_AscNumber() As Variant
    Case_AscNumber = Asc(5)
End Function

Public Function Case_AscType() As Variant
    Case_AscType = TypeName(Asc("a"))
End Function

Public Function Case_AscWHigh() As Variant
    Case_AscWHigh = AscW(ChrW(&HFFFF))
End Function

Public Function Case_AscUnmapped() As Variant
    Case_AscUnmapped = Asc(ChrW(&H3A9))
End Function

Public Function Case_TrimBasic() As Variant
    Case_TrimBasic = Trim("  a b  ")
End Function

Public Function Case_LTrimBasic() As Variant
    Case_LTrimBasic = LTrim("  a  ")
End Function

Public Function Case_RTrimBasic() As Variant
    Case_RTrimBasic = RTrim("  a  ")
End Function

Public Function Case_TrimTabs() As Variant
    Case_TrimTabs = Len(Trim(vbTab & "a" & vbTab))
End Function

Public Function Case_TrimNull() As Variant
    Case_TrimNull = Trim(Null)
End Function

Public Function Case_TrimNumber() As Variant
    Case_TrimNumber = Trim(5)
End Function

Public Function Case_SpaceBasic() As Variant
    Case_SpaceBasic = Len(Space(5))
End Function

Public Function Case_SpaceZero() As Variant
    Case_SpaceZero = Space(0)
End Function

Public Function Case_SpaceNeg() As Variant
    Case_SpaceNeg = Space(-1)
End Function

Public Function Case_SpaceFloat() As Variant
    Case_SpaceFloat = Len(Space(2.5))
End Function

Public Function Case_StringChar() As Variant
    Case_StringChar = String(3, "ab")
End Function

Public Function Case_StringCode() As Variant
    Case_StringCode = String(3, 65)
End Function

Public Function Case_StringZero() As Variant
    Case_StringZero = String(0, "a")
End Function

Public Function Case_StringEmptyChar() As Variant
    Case_StringEmptyChar = String(2, "")
End Function

Public Function Case_StringBigCode() As Variant
    Case_StringBigCode = String(2, 321)
End Function

Public Function Case_StringNeg() As Variant
    Case_StringNeg = String(-1, "a")
End Function

Public Function Case_StringNull() As Variant
    Case_StringNull = String(2, Null)
End Function

Public Function Case_StrReverseBasic() As Variant
    Case_StrReverseBasic = StrReverse("abc")
End Function

Public Function Case_StrReverseEmpty() As Variant
    Case_StrReverseEmpty = StrReverse("")
End Function

Public Function Case_StrReverseNumber() As Variant
    Case_StrReverseNumber = StrReverse(123)
End Function

Public Function Case_StrReverseNull() As Variant
    Case_StrReverseNull = StrReverse(Null)
End Function

Public Function Case_UCaseBasic() As Variant
    Case_UCaseBasic = UCase("abC1")
End Function

Public Function Case_LCaseBasic() As Variant
    Case_LCaseBasic = LCase("ABc1")
End Function

Public Function Case_UCaseNull() As Variant
    Case_UCaseNull = UCase(Null)
End Function

Public Function Case_UCaseAccent() As Variant
    Case_UCaseAccent = AscW(UCase(ChrW(233)))
End Function

Public Function Case_UCaseNumber() As Variant
    Case_UCaseNumber = UCase(1.5)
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
