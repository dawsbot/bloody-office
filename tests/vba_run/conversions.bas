Attribute VB_Name = "Conversions"
' Conversion and numeric functions.

Public Function Case_CIntHalfEven() As Variant
    Case_CIntHalfEven = CInt(2.5)
End Function

Public Function Case_CIntHalfOdd() As Variant
    Case_CIntHalfOdd = CInt(3.5)
End Function

Public Function Case_CIntNegHalf() As Variant
    Case_CIntNegHalf = CInt(-2.5)
End Function

Public Function Case_CIntNegHalfOdd() As Variant
    Case_CIntNegHalfOdd = CInt(-3.5)
End Function

Public Function Case_CIntString() As Variant
    Case_CIntString = CInt("12.5")
End Function

Public Function Case_CIntStringSpaces() As Variant
    Case_CIntStringSpaces = CInt("  7  ")
End Function

Public Function Case_CIntOverflow() As Variant
    Case_CIntOverflow = CInt(32767.5)
End Function

Public Function Case_CIntMin() As Variant
    Case_CIntMin = CInt(-32768.4)
End Function

Public Function Case_CIntBool() As Variant
    Case_CIntBool = CInt(True)
End Function

Public Function Case_CIntEmpty() As Variant
    Case_CIntEmpty = CInt(Empty)
End Function

Public Function Case_CIntNull() As Variant
    Case_CIntNull = CInt(Null)
End Function

Public Function Case_CIntText() As Variant
    Case_CIntText = CInt("abc")
End Function

Public Function Case_CIntDate() As Variant
    Case_CIntDate = CInt(#1/1/1900#)
End Function

Public Function Case_CIntHexString() As Variant
    Case_CIntHexString = CInt("&H10")
End Function

Public Function Case_CIntCurrency() As Variant
    Case_CIntCurrency = CInt(CCur(1.5))
End Function

Public Function Case_CLngHalf() As Variant
    Case_CLngHalf = CLng(0.5)
End Function

Public Function Case_CLngOneHalf() As Variant
    Case_CLngOneHalf = CLng(1.5)
End Function

Public Function Case_CLngBig() As Variant
    Case_CLngBig = CLng(2147483647.4)
End Function

Public Function Case_CLngOverflow() As Variant
    Case_CLngOverflow = CLng(2147483648#)
End Function

Public Function Case_CLngString() As Variant
    Case_CLngString = CLng("1,234")
End Function

Public Function Case_CLngExp() As Variant
    Case_CLngExp = CLng("1e3")
End Function

Public Function Case_CLngNegative() As Variant
    Case_CLngNegative = CLng(-0.5)
End Function

Public Function Case_CLngLngBig() As Variant
    Case_CLngLngBig = CLngLng(9.2E+18)
End Function

Public Function Case_CLngLngString() As Variant
    Case_CLngLngString = CLngLng("123456789012")
End Function

Public Function Case_CByteOk() As Variant
    Case_CByteOk = CByte(255.4)
End Function

Public Function Case_CByteNeg() As Variant
    Case_CByteNeg = CByte(-1)
End Function

Public Function Case_CByteHalf() As Variant
    Case_CByteHalf = CByte(254.5)
End Function

Public Function Case_CByteNegHalf() As Variant
    Case_CByteNegHalf = CByte(-0.5)
End Function

Public Function Case_CBoolZero() As Variant
    Case_CBoolZero = CBool(0)
End Function

Public Function Case_CBoolNonZero() As Variant
    Case_CBoolNonZero = CBool(-0.1)
End Function

Public Function Case_CBoolStringTrue() As Variant
    Case_CBoolStringTrue = CBool("true")
End Function

Public Function Case_CBoolStringFalse() As Variant
    Case_CBoolStringFalse = CBool("False")
End Function

Public Function Case_CBoolStringNum() As Variant
    Case_CBoolStringNum = CBool("0")
End Function

Public Function Case_CBoolStringText() As Variant
    Case_CBoolStringText = CBool("yes")
End Function

Public Function Case_CBoolEmpty() As Variant
    Case_CBoolEmpty = CBool(Empty)
End Function

Public Function Case_CBoolNull() As Variant
    Case_CBoolNull = CBool(Null)
End Function

Public Function Case_CBoolEmptyString() As Variant
    Case_CBoolEmptyString = CBool("")
End Function

Public Function Case_CBoolDate() As Variant
    Case_CBoolDate = CBool(#1/1/2000#)
End Function

Public Function Case_CBoolHashTrue() As Variant
    Case_CBoolHashTrue = CBool("#TRUE#")
End Function

Public Function Case_CCurRound() As Variant
    Case_CCurRound = CCur(1.00005)
End Function

Public Function Case_CCurRoundOdd() As Variant
    Case_CCurRoundOdd = CCur(1.00015)
End Function

Public Function Case_CCurString() As Variant
    Case_CCurString = CCur("$1,234.56")
End Function

Public Function Case_CCurBig() As Variant
    Case_CCurBig = CCur(922337203685477#)
End Function

Public Function Case_CCurOverflow() As Variant
    Case_CCurOverflow = CCur(1E+16)
End Function

Public Function Case_CCurNegRound() As Variant
    Case_CCurNegRound = CCur(-2.00005)
End Function

Public Function Case_CCurBool() As Variant
    Case_CCurBool = CCur(True)
End Function

Public Function Case_CDblString() As Variant
    Case_CDblString = CDbl("1.5e2")
End Function

Public Function Case_CDblComma() As Variant
    Case_CDblComma = CDbl("1,000.25")
End Function

Public Function Case_CDblPercent() As Variant
    Case_CDblPercent = CDbl("50%")
End Function

Public Function Case_CDblDollar() As Variant
    Case_CDblDollar = CDbl("$3")
End Function

Public Function Case_CDblParen() As Variant
    Case_CDblParen = CDbl("(5)")
End Function

Public Function Case_CDblDate() As Variant
    Case_CDblDate = CDbl(#1/2/2000 6:00:00 AM#)
End Function

Public Function Case_CDblBool() As Variant
    Case_CDblBool = CDbl(False)
End Function

Public Function Case_CDblText() As Variant
    Case_CDblText = CDbl("1.2.3")
End Function

Public Function Case_CDblHex() As Variant
    Case_CDblHex = CDbl("&HFF")
End Function

Public Function Case_CDblOct() As Variant
    Case_CDblOct = CDbl("&O10")
End Function

Public Function Case_CDblLeadingPlus() As Variant
    Case_CDblLeadingPlus = CDbl("+4")
End Function

Public Function Case_CDblTrailingMinus() As Variant
    Case_CDblTrailingMinus = CDbl("4-")
End Function

Public Function Case_CDblSpaces() As Variant
    Case_CDblSpaces = CDbl(" 1 ")
End Function

Public Function Case_CDblD() As Variant
    Case_CDblD = CDbl("1d2")
End Function

Public Function Case_CDblEmptyString() As Variant
    Case_CDblEmptyString = CDbl("")
End Function

Public Function Case_CSngPrecision() As Variant
    Case_CSngPrecision = CSng(1.23456789)
End Function

Public Function Case_CSngDouble() As Variant
    Case_CSngDouble = CDbl(CSng(0.1))
End Function

Public Function Case_CSngOverflow() As Variant
    Case_CSngOverflow = CSng(1E+39)
End Function

Public Function Case_CSngTiny() As Variant
    Case_CSngTiny = CSng(1E-50)
End Function

Public Function Case_CSngString() As Variant
    Case_CSngString = CSng("3.4028235E+38")
End Function

Public Function Case_CStrBool() As Variant
    Case_CStrBool = CStr(True)
End Function

Public Function Case_CStrEmpty() As Variant
    Case_CStrEmpty = CStr(Empty)
End Function

Public Function Case_CStrNull() As Variant
    Case_CStrNull = CStr(Null)
End Function

Public Function Case_CStrDate() As Variant
    Case_CStrDate = CStr(#1/2/2000#)
End Function

Public Function Case_CStrDateTime() As Variant
    Case_CStrDateTime = CStr(#1/2/2000 3:04:05 PM#)
End Function

Public Function Case_CStrTime() As Variant
    Case_CStrTime = CStr(#3:04:05 AM#)
End Function

Public Function Case_CStrError() As Variant
    Case_CStrError = CStr(CVErr(5))
End Function

Public Function Case_CStrNegDate() As Variant
    Case_CStrNegDate = CStr(CDate(-1.5))
End Function

Public Function Case_CStrMidnight() As Variant
    Case_CStrMidnight = CStr(#1/1/2000 12:00:00 AM#)
End Function

Public Function Case_CStrNoon() As Variant
    Case_CStrNoon = CStr(#1/1/2000 12:00:00 PM#)
End Function

Public Function Case_CDateString() As Variant
    Case_CDateString = CDate("2024-03-05")
End Function

Public Function Case_CDateUS() As Variant
    Case_CDateUS = CDate("3/5/2024")
End Function

Public Function Case_CDateMonthName() As Variant
    Case_CDateMonthName = CDate("March 5, 2024")
End Function

Public Function Case_CDateShortMonth() As Variant
    Case_CDateShortMonth = CDate("5 Mar 2024")
End Function

Public Function Case_CDateTime() As Variant
    Case_CDateTime = CDate("14:30")
End Function

Public Function Case_CDateTimePM() As Variant
    Case_CDateTimePM = CDate("2:30 PM")
End Function

Public Function Case_CDateNumber() As Variant
    Case_CDateNumber = CDate(45000.25)
End Function

Public Function Case_CDateNumString() As Variant
    Case_CDateNumString = CDate("45000")
End Function

Public Function Case_CDateBad() As Variant
    Case_CDateBad = CDate("hello")
End Function

Public Function Case_CDateSwap() As Variant
    Case_CDateSwap = CDate("25/12/2020")
End Function

Public Function Case_CDateTwoDigit() As Variant
    Case_CDateTwoDigit = CDate("1/2/29")
End Function

Public Function Case_CDateTwoDigit30() As Variant
    Case_CDateTwoDigit30 = CDate("1/2/30")
End Function

Public Function Case_CDateOverflow() As Variant
    Case_CDateOverflow = CDate(3000000)
End Function

Public Function Case_CDateBool() As Variant
    Case_CDateBool = CDate(True)
End Function

Public Function Case_CDateInvalidDay() As Variant
    Case_CDateInvalidDay = CDate("2/30/2024")
End Function

Public Function Case_CVarKeeps() As Variant
    Case_CVarKeeps = TypeName(CVar(5&))
End Function

Public Function Case_CVErrType() As Variant
    Case_CVErrType = VarType(CVErr(13))
End Function

Public Function Case_CVErrIsError() As Variant
    Case_CVErrIsError = IsError(CVErr(13))
End Function

Public Function Case_IntPositive() As Variant
    Case_IntPositive = Int(2.7)
End Function

Public Function Case_IntNegative() As Variant
    Case_IntNegative = Int(-2.3)
End Function

Public Function Case_FixNegative() As Variant
    Case_FixNegative = Fix(-2.7)
End Function

Public Function Case_IntString() As Variant
    Case_IntString = Int("3.9")
End Function

Public Function Case_IntCurrency() As Variant
    Case_IntCurrency = Int(CCur(-1.5))
End Function

Public Function Case_IntDate() As Variant
    Case_IntDate = Int(#1/1/2000 6:00:00 PM#)
End Function

Public Function Case_IntBool() As Variant
    Case_IntBool = Int(True)
End Function

Public Function Case_IntEmpty() As Variant
    Case_IntEmpty = Int(Empty)
End Function

Public Function Case_IntNull() As Variant
    Case_IntNull = Int(Null)
End Function

Public Function Case_IntSingle() As Variant
    Case_IntSingle = Int(CSng(-0.5))
End Function

Public Function Case_IntByte() As Variant
    Case_IntByte = Int(CByte(9))
End Function

Public Function Case_FixString() As Variant
    Case_FixString = Fix("-3.9")
End Function

Public Function Case_AbsInteger() As Variant
    Case_AbsInteger = Abs(-5)
End Function

Public Function Case_AbsIntegerMin() As Variant
    Case_AbsIntegerMin = Abs(CInt(-32768))
End Function

Public Function Case_AbsBool() As Variant
    Case_AbsBool = Abs(True)
End Function

Public Function Case_AbsString() As Variant
    Case_AbsString = Abs("-2.5")
End Function

Public Function Case_AbsCurrency() As Variant
    Case_AbsCurrency = Abs(CCur(-3))
End Function

Public Function Case_AbsDate() As Variant
    Case_AbsDate = Abs(#1/1/1800#)
End Function

Public Function Case_AbsNull() As Variant
    Case_AbsNull = Abs(Null)
End Function

Public Function Case_AbsEmpty() As Variant
    Case_AbsEmpty = Abs(Empty)
End Function

Public Function Case_AbsLongMin() As Variant
    Case_AbsLongMin = Abs(CLng(-2147483648#))
End Function

Public Function Case_SgnNegative() As Variant
    Case_SgnNegative = Sgn(-0.1)
End Function

Public Function Case_SgnZero() As Variant
    Case_SgnZero = Sgn(0)
End Function

Public Function Case_SgnString() As Variant
    Case_SgnString = Sgn("5")
End Function

Public Function Case_SgnNull() As Variant
    Case_SgnNull = Sgn(Null)
End Function

Public Function Case_SgnEmpty() As Variant
    Case_SgnEmpty = Sgn(Empty)
End Function

Public Function Case_RoundHalfEven() As Variant
    Case_RoundHalfEven = Round(2.5)
End Function

Public Function Case_RoundHalfOdd() As Variant
    Case_RoundHalfOdd = Round(3.5)
End Function

Public Function Case_RoundDigits() As Variant
    Case_RoundDigits = Round(2.345, 2)
End Function

Public Function Case_RoundDigits2() As Variant
    Case_RoundDigits2 = Round(2.355, 2)
End Function

Public Function Case_RoundNeg() As Variant
    Case_RoundNeg = Round(-2.5)
End Function

Public Function Case_RoundCurrency() As Variant
    Case_RoundCurrency = Round(CCur(1.2345), 3)
End Function

Public Function Case_RoundString() As Variant
    Case_RoundString = Round("1.25", 1)
End Function

Public Function Case_RoundInteger() As Variant
    Case_RoundInteger = Round(7)
End Function

Public Function Case_RoundSingle() As Variant
    Case_RoundSingle = Round(CSng(1.5))
End Function

Public Function Case_RoundNegDigits() As Variant
    Case_RoundNegDigits = Round(1.5, -1)
End Function

Public Function Case_RoundBool() As Variant
    Case_RoundBool = Round(True)
End Function

Public Function Case_RoundDate() As Variant
    Case_RoundDate = Round(#1/1/2000 6:00:00 PM#)
End Function

Public Function Case_RoundLarge() As Variant
    Case_RoundLarge = Round(1234567.891, 2)
End Function

Public Function Case_RoundPointFive() As Variant
    Case_RoundPointFive = Round(0.125, 2)
End Function

Public Function Case_RoundNull() As Variant
    Case_RoundNull = Round(Null)
End Function

Public Function Case_HexInteger() As Variant
    Case_HexInteger = Hex(255)
End Function

Public Function Case_HexNegInteger() As Variant
    Case_HexNegInteger = Hex(-1)
End Function

Public Function Case_HexLong() As Variant
    Case_HexLong = Hex(65536)
End Function

Public Function Case_HexNegLong() As Variant
    Case_HexNegLong = Hex(-65536)
End Function

Public Function Case_HexDouble() As Variant
    Case_HexDouble = Hex(255.5)
End Function

Public Function Case_HexString() As Variant
    Case_HexString = Hex("16")
End Function

Public Function Case_HexNull() As Variant
    Case_HexNull = Hex(Null)
End Function

Public Function Case_HexEmpty() As Variant
    Case_HexEmpty = Hex(Empty)
End Function

Public Function Case_HexByte() As Variant
    Case_HexByte = Hex(CByte(10))
End Function

Public Function Case_HexLongLong() As Variant
    Case_HexLongLong = Hex(CLngLng(-1))
End Function

Public Function Case_HexNegIntMin() As Variant
    Case_HexNegIntMin = Hex(CInt(-32768))
End Function

Public Function Case_OctNegative() As Variant
    Case_OctNegative = Oct(-1)
End Function

Public Function Case_OctValue() As Variant
    Case_OctValue = Oct(64)
End Function

Public Function Case_HexBool() As Variant
    Case_HexBool = Hex(True)
End Function

Public Function Case_ValSimple() As Variant
    Case_ValSimple = Val("12abc")
End Function

Public Function Case_ValSpaces() As Variant
    Case_ValSpaces = Val(" 1 2 3")
End Function

Public Function Case_ValHex() As Variant
    Case_ValHex = Val("&HFF")
End Function

Public Function Case_ValHexNeg() As Variant
    Case_ValHexNeg = Val("&HFFFF")
End Function

Public Function Case_ValOct() As Variant
    Case_ValOct = Val("&O17")
End Function

Public Function Case_ValDecimal() As Variant
    Case_ValDecimal = Val("3.14.15")
End Function

Public Function Case_ValExp() As Variant
    Case_ValExp = Val("1e3x")
End Function

Public Function Case_ValNothing() As Variant
    Case_ValNothing = Val("abc")
End Function

Public Function Case_ValNegative() As Variant
    Case_ValNegative = Val("-4.5")
End Function

Public Function Case_ValComma() As Variant
    Case_ValComma = Val("1,234")
End Function

Public Function Case_ValType() As Variant
    Case_ValType = TypeName(Val("5"))
End Function

Public Function Case_ValLeadingDot() As Variant
    Case_ValLeadingDot = Val(".5")
End Function

Public Function Case_ValTab() As Variant
    Case_ValTab = Val(vbTab & "7")
End Function

Public Function Case_ValPlus() As Variant
    Case_ValPlus = Val("+8")
End Function

Public Function Case_ValDollar() As Variant
    Case_ValDollar = Val("$8")
End Function

Public Function Case_ValHexLong() As Variant
    Case_ValHexLong = Val("&HFFFF&")
End Function

Public Function Case_SqrValue() As Variant
    Case_SqrValue = Sqr(2)
End Function

Public Function Case_SqrNegative() As Variant
    Case_SqrNegative = Sqr(-1)
End Function

Public Function Case_ExpOverflow() As Variant
    Case_ExpOverflow = Exp(710)
End Function

Public Function Case_LogZero() As Variant
    Case_LogZero = Log(0)
End Function

Public Function Case_LogValue() As Variant
    Case_LogValue = Log(10)
End Function

Public Function Case_AtnValue() As Variant
    Case_AtnValue = Atn(1) * 4
End Function

Public Function Case_SinType() As Variant
    Case_SinType = TypeName(Sin(CSng(1)))
End Function

Public Function Case_PowerType() As Variant
    Case_PowerType = TypeName(CInt(2) ^ CInt(2))
End Function

Public Function Case_PowerNegFrac() As Variant
    Case_PowerNegFrac = (-8) ^ (1 / 3)
End Function

Public Function Case_PowerZeroNeg() As Variant
    Case_PowerZeroNeg = 0 ^ -1
End Function

Public Function Case_PowerZeroZero() As Variant
    Case_PowerZeroZero = 0 ^ 0
End Function

Public Function Case_PowerNegInt() As Variant
    Case_PowerNegInt = (-2) ^ 3
End Function

Public Function Case_PowerRightAssoc() As Variant
    Case_PowerRightAssoc = 2 ^ 3 ^ 2
End Function

Public Function Case_NegPower() As Variant
    Case_NegPower = -2 ^ 2
End Function
