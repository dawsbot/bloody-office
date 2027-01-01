Attribute VB_Name = "Literals"
' Literal typing, type suffixes, radix literals and CStr of numbers.

Public Function Case_SmallInteger() As Variant
    Case_SmallInteger = 1
End Function

Public Function Case_IntegerMax() As Variant
    Case_IntegerMax = 32767
End Function

Public Function Case_IntegerMin() As Variant
    Case_IntegerMin = -32768
End Function

Public Function Case_LongLiteral() As Variant
    Case_LongLiteral = 32768
End Function

Public Function Case_LongMax() As Variant
    Case_LongMax = 2147483647
End Function

Public Function Case_BeyondLong() As Variant
    Case_BeyondLong = 2147483648#
End Function

Public Function Case_DecimalLiteral() As Variant
    Case_DecimalLiteral = 1.5
End Function

Public Function Case_ExponentLiteral() As Variant
    Case_ExponentLiteral = 1E+3
End Function

Public Function Case_SuffixInteger() As Variant
    Case_SuffixInteger = 5%
End Function

Public Function Case_SuffixLong() As Variant
    Case_SuffixLong = 5&
End Function

Public Function Case_SuffixSingle() As Variant
    Case_SuffixSingle = 5!
End Function

Public Function Case_SuffixDouble() As Variant
    Case_SuffixDouble = 5#
End Function

Public Function Case_SuffixCurrency() As Variant
    Case_SuffixCurrency = 5@
End Function

Public Function Case_SuffixLongLong() As Variant
    Case_SuffixLongLong = 5^
End Function

Public Function Case_SingleOneTenth() As Variant
    Case_SingleOneTenth = 0.1!
End Function

Public Function Case_SingleThird() As Variant
    Case_SingleThird = CSng(1) / 3
End Function

Public Function Case_HexSmall() As Variant
    Case_HexSmall = &HFF
End Function

Public Function Case_HexNegative() As Variant
    Case_HexNegative = &HFFFF
End Function

Public Function Case_HexLongSuffix() As Variant
    Case_HexLongSuffix = &HFFFF&
End Function

Public Function Case_HexLong() As Variant
    Case_HexLong = &H10000
End Function

Public Function Case_HexLongNegative() As Variant
    Case_HexLongNegative = &HFFFFFFFF
End Function

Public Function Case_HexMinInteger() As Variant
    Case_HexMinInteger = &H8000
End Function

Public Function Case_OctalSmall() As Variant
    Case_OctalSmall = &O17
End Function

Public Function Case_OctalNegative() As Variant
    Case_OctalNegative = &O177777
End Function

Public Function Case_HexLongLong() As Variant
    Case_HexLongLong = &HFF^
End Function

Public Function Case_HexPlusOne() As Variant
    Case_HexPlusOne = &HFFFF + 1
End Function

Public Function Case_StringLiteral() As Variant
    Case_StringLiteral = "say ""hi"""
End Function

Public Function Case_EmptyString() As Variant
    Case_EmptyString = ""
End Function

Public Function Case_DateLiteral() As Variant
    Case_DateLiteral = #2/29/2024#
End Function

Public Function Case_DateTimeLiteral() As Variant
    Case_DateTimeLiteral = #2/29/2024 1:30:05 PM#
End Function

Public Function Case_TimeLiteral() As Variant
    Case_TimeLiteral = #6:00:00 AM#
End Function

Public Function Case_DateZero() As Variant
    Case_DateZero = #12/30/1899#
End Function

Public Function Case_TrueLiteral() As Variant
    Case_TrueLiteral = True
End Function

Public Function Case_NegatedTrue() As Variant
    Case_NegatedTrue = -True
End Function

Public Function Case_NotZero() As Variant
    Case_NotZero = Not 0
End Function

Public Function Case_NotTrue() As Variant
    Case_NotTrue = Not True
End Function

Public Function Case_NegatedLiteralType() As Variant
    Case_NegatedLiteralType = -32768
End Function

Public Function Case_NegateIntegerMin() As Variant
    Dim v As Variant
    v = -32768
    Case_NegateIntegerMin = -v
End Function

Public Function Case_NegateTypedIntegerMin() As Variant
    Dim i As Integer
    i = -32768
    Case_NegateTypedIntegerMin = -i
End Function

Public Function Case_NegateByte() As Variant
    Dim b As Byte
    b = 5
    Case_NegateByte = -b
End Function

Public Function Case_NegateEmpty() As Variant
    Case_NegateEmpty = -Empty
End Function

Public Function Case_NegateString() As Variant
    Case_NegateString = -"3"
End Function

Public Function Case_NegateCurrency() As Variant
    Case_NegateCurrency = -CCur(2.5)
End Function

Public Function Case_NegateDate() As Variant
    Case_NegateDate = -#1/1/2000#
End Function

Public Function Case_UnaryPlusString() As Variant
    Case_UnaryPlusString = +"3"
End Function

Public Function Case_CStrDoubleThird() As Variant
    Case_CStrDoubleThird = CStr(1 / 3)
End Function

Public Function Case_CStrTwoThirds() As Variant
    Case_CStrTwoThirds = CStr(2 / 3)
End Function

Public Function Case_CStrLarge() As Variant
    Case_CStrLarge = CStr(123456789012345#)
End Function

Public Function Case_CStrSixteenDigits() As Variant
    Case_CStrSixteenDigits = CStr(1234567890123456#)
End Function

Public Function Case_CStrE15() As Variant
    Case_CStrE15 = CStr(1E+15)
End Function

Public Function Case_CStrE14() As Variant
    Case_CStrE14 = CStr(1E+14)
End Function

Public Function Case_CStrE20() As Variant
    Case_CStrE20 = CStr(1E+20)
End Function

Public Function Case_CStrSmallE14() As Variant
    Case_CStrSmallE14 = CStr(1E-14)
End Function

Public Function Case_CStrSmallE15() As Variant
    Case_CStrSmallE15 = CStr(1E-15)
End Function

Public Function Case_CStrSmallE16() As Variant
    Case_CStrSmallE16 = CStr(1E-16)
End Function

Public Function Case_CStrSmall2() As Variant
    Case_CStrSmall2 = CStr(1.5E-10)
End Function

Public Function Case_CStrSmall3() As Variant
    Case_CStrSmall3 = CStr(0.000123456789)
End Function

Public Function Case_CStrSmall4() As Variant
    Case_CStrSmall4 = CStr(1.23456789012345E-05)
End Function

Public Function Case_CStrPointOne() As Variant
    Case_CStrPointOne = CStr(0.1 + 0.2)
End Function

Public Function Case_CStrNegativeSmall() As Variant
    Case_CStrNegativeSmall = CStr(-0.00001)
End Function

Public Function Case_CStrMaxDouble() As Variant
    Case_CStrMaxDouble = CStr(1.79769313486231E+308)
End Function

Public Function Case_CStrTinyDouble() As Variant
    Case_CStrTinyDouble = CStr(4.94065645841247E-324)
End Function

Public Function Case_CStrRoundsTo15() As Variant
    Case_CStrRoundsTo15 = CStr(0.999999999999999944)
End Function

Public Function Case_CStrNinesUp() As Variant
    Case_CStrNinesUp = CStr(999999999999999.9)
End Function

Public Function Case_CStrSingleLarge() As Variant
    Case_CStrSingleLarge = CStr(CSng(12345678))
End Function

Public Function Case_CStrSingleSmall() As Variant
    Case_CStrSingleSmall = CStr(CSng(0.000001234))
End Function

Public Function Case_CStrSingleTenth() As Variant
    Case_CStrSingleTenth = CStr(CSng(0.1))
End Function

Public Function Case_CStrSingleSeven() As Variant
    Case_CStrSingleSeven = CStr(CSng(1234567))
End Function

Public Function Case_CStrSingleE7() As Variant
    Case_CStrSingleE7 = CStr(CSng(10000000))
End Function

Public Function Case_CStrSingleSmallE() As Variant
    Case_CStrSingleSmallE = CStr(CSng(0.01) / 3)
End Function

Public Function Case_CStrCurrency() As Variant
    Case_CStrCurrency = CStr(CCur(1234.5))
End Function

Public Function Case_CStrCurrencyMax() As Variant
    Case_CStrCurrencyMax = CStr(CCur("922337203685477.5807"))
End Function

Public Function Case_CStrCurrencyNeg() As Variant
    Case_CStrCurrencyNeg = CStr(CCur(-0.0001))
End Function

Public Function Case_CStrDoubleNegZero() As Variant
    Case_CStrDoubleNegZero = CStr(-0#)
End Function

Public Function Case_StrPositive() As Variant
    Case_StrPositive = Str(42)
End Function

Public Function Case_StrNegative() As Variant
    Case_StrNegative = Str(-4.5)
End Function

Public Function Case_StrSmall() As Variant
    Case_StrSmall = Str(0.0001)
End Function

Public Function Case_StrDate() As Variant
    Case_StrDate = Str(#1/2/2003#)
End Function

Public Function Case_StrBoolean() As Variant
    Case_StrBoolean = Str(True)
End Function

Public Function Case_StrString() As Variant
    Case_StrString = Str("7.5")
End Function

Public Function Case_StrCurrency() As Variant
    Case_StrCurrency = Str(CCur(3.25))
End Function

Public Function Case_StrLarge() As Variant
    Case_StrLarge = Str(1E+20)
End Function

Public Function Case_ConcatNumber() As Variant
    Case_ConcatNumber = "n=" & 1.5 & "|" & -2 & "|" & 1E+16
End Function

Public Function Case_ConcatBoolean() As Variant
    Case_ConcatBoolean = True & "|" & False
End Function

Public Function Case_ConcatNull() As Variant
    Case_ConcatNull = "a" & Null & "b"
End Function

Public Function Case_ConcatDate() As Variant
    Case_ConcatDate = "d:" & #3/4/2005 10:00:00 PM#
End Function

Public Function Case_ConcatType() As Variant
    Case_ConcatType = 1 & 2
End Function

Public Function Case_NullPlusNull() As Variant
    Case_NullPlusNull = Null & Null
End Function
