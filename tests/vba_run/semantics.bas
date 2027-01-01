Attribute VB_Name = "semantics"
Option Explicit

Private Function StaticTick() As Long
    Static n As Long
    n = n + 1
    StaticTick = n
End Function

Private Static Function StaticAll() As String
    Dim k As Long
    Dim s As String
    k = k + 1
    s = s & "x"
    StaticAll = k & s & ","
End Function

Private Function StaticFail(ByVal boom As Boolean) As Long
    Static n As Long
    n = n + 1
    If boom Then Err.Raise 5
    StaticFail = n
End Function

Public Function Case_IIfTrue() As Variant
    Case_IIfTrue = IIf(True, "a", "b")
End Function

Public Function Case_IIfNull() As Variant
    Case_IIfNull = IIf(Null, "a", "b")
End Function

Public Function Case_IIfNumber() As Variant
    Case_IIfNumber = IIf(2, 1, 2.5)
End Function

Public Function Case_IIfString() As Variant
    Case_IIfString = IIf("0", "a", "b")
End Function

Public Function Case_IIfEmpty() As Variant
    Case_IIfEmpty = IIf(Empty, 1, 2)
End Function

Public Function Case_ChooseFirst() As Variant
    Case_ChooseFirst = Choose(1, "x", "y")
End Function

Public Function Case_ChooseFraction() As Variant
    Case_ChooseFraction = Choose(2.7, "x", "y", "z")
End Function

Public Function Case_ChooseOut() As Variant
    Case_ChooseOut = IsNull(Choose(4, "x", "y"))
End Function

Public Function Case_ChooseZero() As Variant
    Case_ChooseZero = IsNull(Choose(0, "x"))
End Function

Public Function Case_ChooseStringIndex() As Variant
    Case_ChooseStringIndex = Choose("2", "x", "y")
End Function

Public Function Case_SwitchSecond() As Variant
    Case_SwitchSecond = Switch(False, 1, True, 2)
End Function

Public Function Case_SwitchNone() As Variant
    Case_SwitchNone = IsNull(Switch(False, 1))
End Function

Public Function Case_SwitchNumberCond() As Variant
    Case_SwitchNumberCond = Switch(0, "a", 5, "b")
End Function

Public Function Case_TypeNameEmpty() As Variant
    Case_TypeNameEmpty = TypeName(Empty)
End Function

Public Function Case_TypeNameNull() As Variant
    Case_TypeNameNull = TypeName(Null)
End Function

Public Function Case_TypeNameInt() As Variant
    Case_TypeNameInt = TypeName(5)
End Function

Public Function Case_TypeNameLong() As Variant
    Case_TypeNameLong = TypeName(50000)
End Function

Public Function Case_TypeNameDouble() As Variant
    Case_TypeNameDouble = TypeName(1.5)
End Function

Public Function Case_TypeNameSingle() As Variant
    Case_TypeNameSingle = TypeName(1.5!)
End Function

Public Function Case_TypeNameCur() As Variant
    Case_TypeNameCur = TypeName(1.5@)
End Function

Public Function Case_TypeNameDate() As Variant
    Case_TypeNameDate = TypeName(#1/2/2003#)
End Function

Public Function Case_TypeNameBool() As Variant
    Case_TypeNameBool = TypeName(True)
End Function

Public Function Case_TypeNameString() As Variant
    Case_TypeNameString = TypeName("")
End Function

Public Function Case_TypeNameByte() As Variant
    Case_TypeNameByte = TypeName(CByte(1))
End Function

Public Function Case_TypeNameError() As Variant
    Case_TypeNameError = TypeName(CVErr(5))
End Function

Public Function Case_TypeNameDecimal() As Variant
    Case_TypeNameDecimal = TypeName(CDec(1))
End Function

Public Function Case_TypeNameLongLong() As Variant
    Case_TypeNameLongLong = TypeName(CLngLng(1))
End Function

Public Function Case_TypeNameNothing() As Variant
    Case_TypeNameNothing = TypeName(Nothing)
End Function

Public Function Case_TypeNameCollection() As Variant
    Case_TypeNameCollection = TypeName(New Collection)
End Function

Public Function Case_TypeNameArrayLit() As Variant
    Case_TypeNameArrayLit = TypeName(Array())
End Function

Public Function Case_TypeNameSplit() As Variant
    Case_TypeNameSplit = TypeName(Split("a"))
End Function

Public Function Case_VarTypeEmpty() As Variant
    Case_VarTypeEmpty = VarType(Empty)
End Function

Public Function Case_VarTypeNull() As Variant
    Case_VarTypeNull = VarType(Null)
End Function

Public Function Case_VarTypeInt() As Variant
    Case_VarTypeInt = VarType(1)
End Function

Public Function Case_VarTypeLong() As Variant
    Case_VarTypeLong = VarType(1&)
End Function

Public Function Case_VarTypeSingle() As Variant
    Case_VarTypeSingle = VarType(1!)
End Function

Public Function Case_VarTypeDouble() As Variant
    Case_VarTypeDouble = VarType(1#)
End Function

Public Function Case_VarTypeCur() As Variant
    Case_VarTypeCur = VarType(1@)
End Function

Public Function Case_VarTypeDate() As Variant
    Case_VarTypeDate = VarType(Now)
End Function

Public Function Case_VarTypeString() As Variant
    Case_VarTypeString = VarType("a")
End Function

Public Function Case_VarTypeBool() As Variant
    Case_VarTypeBool = VarType(False)
End Function

Public Function Case_VarTypeError() As Variant
    Case_VarTypeError = VarType(CVErr(1))
End Function

Public Function Case_VarTypeByte() As Variant
    Case_VarTypeByte = VarType(CByte(2))
End Function

Public Function Case_VarTypeArray() As Variant
    Case_VarTypeArray = VarType(Array(1))
End Function

Public Function Case_VarTypeSplit() As Variant
    Case_VarTypeSplit = VarType(Split("a"))
End Function

Public Function Case_VarTypeNothing() As Variant
    Case_VarTypeNothing = VarType(Nothing)
End Function

Public Function Case_VarTypeLongLong() As Variant
    Case_VarTypeLongLong = VarType(CLngLng(2))
End Function

Public Function Case_VarTypeDecimal() As Variant
    Case_VarTypeDecimal = VarType(CDec(2))
End Function

Public Function Case_IsNumericInt() As Variant
    Case_IsNumericInt = IsNumeric(5)
End Function

Public Function Case_IsNumericText() As Variant
    Case_IsNumericText = IsNumeric("5")
End Function

Public Function Case_IsNumericSpace() As Variant
    Case_IsNumericSpace = IsNumeric(" 5 ")
End Function

Public Function Case_IsNumericHex() As Variant
    Case_IsNumericHex = IsNumeric("&H10")
End Function

Public Function Case_IsNumericExp() As Variant
    Case_IsNumericExp = IsNumeric("1e3")
End Function

Public Function Case_IsNumericComma() As Variant
    Case_IsNumericComma = IsNumeric("1,000")
End Function

Public Function Case_IsNumericCurrency() As Variant
    Case_IsNumericCurrency = IsNumeric("$5")
End Function

Public Function Case_IsNumericEmpty() As Variant
    Case_IsNumericEmpty = IsNumeric(Empty)
End Function

Public Function Case_IsNumericEmptyString() As Variant
    Case_IsNumericEmptyString = IsNumeric("")
End Function

Public Function Case_IsNumericNull() As Variant
    Case_IsNumericNull = IsNumeric(Null)
End Function

Public Function Case_IsNumericBool() As Variant
    Case_IsNumericBool = IsNumeric(True)
End Function

Public Function Case_IsNumericDate() As Variant
    Case_IsNumericDate = IsNumeric(#1/1/2000#)
End Function

Public Function Case_IsNumericWord() As Variant
    Case_IsNumericWord = IsNumeric("abc")
End Function

Public Function Case_IsNumericParen() As Variant
    Case_IsNumericParen = IsNumeric("(5)")
End Function

Public Function Case_IsNumericTrailingMinus() As Variant
    Case_IsNumericTrailingMinus = IsNumeric("5-")
End Function

Public Function Case_IsNumericDots() As Variant
    Case_IsNumericDots = IsNumeric("1.2.3")
End Function

Public Function Case_IsNumericError() As Variant
    Case_IsNumericError = IsNumeric(CVErr(1))
End Function

Public Function Case_IsNumericPercent() As Variant
    Case_IsNumericPercent = IsNumeric("5%")
End Function

Public Function Case_IsDateLiteral() As Variant
    Case_IsDateLiteral = IsDate(#1/1/2000#)
End Function

Public Function Case_IsDateText() As Variant
    Case_IsDateText = IsDate("2000-01-31")
End Function

Public Function Case_IsDateSlash() As Variant
    Case_IsDateSlash = IsDate("1/31/2000")
End Function

Public Function Case_IsDateBad() As Variant
    Case_IsDateBad = IsDate("31/31/2000")
End Function

Public Function Case_IsDateNumber() As Variant
    Case_IsDateNumber = IsDate(5)
End Function

Public Function Case_IsDateWord() As Variant
    Case_IsDateWord = IsDate("January 5, 2001")
End Function

Public Function Case_IsDateTime() As Variant
    Case_IsDateTime = IsDate("10:30")
End Function

Public Function Case_IsDateEmpty() As Variant
    Case_IsDateEmpty = IsDate(Empty)
End Function

Public Function Case_IsDateNull() As Variant
    Case_IsDateNull = IsDate(Null)
End Function

Public Function Case_IsDateEmptyString() As Variant
    Case_IsDateEmptyString = IsDate("")
End Function

Public Function Case_IsDateNumericString() As Variant
    Case_IsDateNumericString = IsDate("5")
End Function

Public Function Case_IsEmptyZero() As Variant
    Case_IsEmptyZero = IsEmpty(0)
End Function

Public Function Case_IsEmptyString() As Variant
    Case_IsEmptyString = IsEmpty("")
End Function

Public Function Case_IsEmptyNull() As Variant
    Case_IsEmptyNull = IsEmpty(Null)
End Function

Public Function Case_IsNullEmpty() As Variant
    Case_IsNullEmpty = IsNull(Empty)
End Function

Public Function Case_IsNullExpr() As Variant
    Case_IsNullExpr = IsNull(Null + 1)
End Function

Public Function Case_IsNullConcat() As Variant
    Case_IsNullConcat = IsNull(Null & "")
End Function

Public Function Case_IsArrayArray() As Variant
    Case_IsArrayArray = IsArray(Array())
End Function

Public Function Case_IsArrayString() As Variant
    Case_IsArrayString = IsArray("a")
End Function

Public Function Case_IsObjectNothing() As Variant
    Case_IsObjectNothing = IsObject(Nothing)
End Function

Public Function Case_IsObjectCollection() As Variant
    Case_IsObjectCollection = IsObject(New Collection)
End Function

Public Function Case_IsObjectNumber() As Variant
    Case_IsObjectNumber = IsObject(1)
End Function

Public Function Case_IsErrorCVErr() As Variant
    Case_IsErrorCVErr = IsError(CVErr(7))
End Function

Public Function Case_IsErrorNumber() As Variant
    Case_IsErrorNumber = IsError(7)
End Function

Public Function Case_DateSerialBasic() As Variant
    Case_DateSerialBasic = DateSerial(2024, 2, 29)
End Function

Public Function Case_DateSerialOverflowMonth() As Variant
    Case_DateSerialOverflowMonth = DateSerial(2024, 13, 1)
End Function

Public Function Case_DateSerialZeroDay() As Variant
    Case_DateSerialZeroDay = DateSerial(2024, 3, 0)
End Function

Public Function Case_DateSerialNegativeMonth() As Variant
    Case_DateSerialNegativeMonth = DateSerial(2024, -1, 15)
End Function

Public Function Case_DateSerialYear30() As Variant
    Case_DateSerialYear30 = DateSerial(30, 1, 1)
End Function

Public Function Case_DateSerialYear29() As Variant
    Case_DateSerialYear29 = DateSerial(29, 1, 1)
End Function

Public Function Case_DateSerialYear49() As Variant
    Case_DateSerialYear49 = DateSerial(49, 6, 1)
End Function

Public Function Case_DateSerialYear50() As Variant
    Case_DateSerialYear50 = DateSerial(50, 6, 1)
End Function

Public Function Case_DateSerialYear99() As Variant
    Case_DateSerialYear99 = DateSerial(99, 12, 31)
End Function

Public Function Case_DateSerialYear100() As Variant
    Case_DateSerialYear100 = DateSerial(100, 1, 1)
End Function

Public Function Case_DateSerialYear0() As Variant
    Case_DateSerialYear0 = DateSerial(0, 1, 1)
End Function

Public Function Case_DateSerialBigDay() As Variant
    Case_DateSerialBigDay = DateSerial(2000, 1, 400)
End Function

Public Function Case_DateSerialFraction() As Variant
    Case_DateSerialFraction = DateSerial(2000.6, 1.5, 1.5)
End Function

Public Function Case_DateSerialOut() As Variant
    Case_DateSerialOut = DateSerial(10000, 1, 1)
End Function

Public Function Case_DateSerialTypeName() As Variant
    Case_DateSerialTypeName = TypeName(DateSerial(2000, 1, 1))
End Function

Public Function Case_TimeSerialBasic() As Variant
    Case_TimeSerialBasic = TimeSerial(13, 5, 9)
End Function

Public Function Case_TimeSerialOverflow() As Variant
    Case_TimeSerialOverflow = TimeSerial(25, 0, 0)
End Function

Public Function Case_TimeSerialNegative() As Variant
    Case_TimeSerialNegative = TimeSerial(0, -1, 0)
End Function

Public Function Case_TimeSerialSeconds() As Variant
    Case_TimeSerialSeconds = TimeSerial(0, 0, 3661)
End Function

Public Function Case_TimeSerialMidnight() As Variant
    Case_TimeSerialMidnight = TimeSerial(0, 0, 0)
End Function

Public Function Case_TimeSerialNoon() As Variant
    Case_TimeSerialNoon = TimeSerial(12, 0, 0)
End Function

Public Function Case_TimeSerialDouble() As Variant
    Case_TimeSerialDouble = CDbl(TimeSerial(6, 0, 0))
End Function

Public Function Case_DatePartsYear() As Variant
    Case_DatePartsYear = Year(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_DatePartsMonth() As Variant
    Case_DatePartsMonth = Month(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_DatePartsDay() As Variant
    Case_DatePartsDay = Day(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_DatePartsHour() As Variant
    Case_DatePartsHour = Hour(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_DatePartsMinute() As Variant
    Case_DatePartsMinute = Minute(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_DatePartsSecond() As Variant
    Case_DatePartsSecond = Second(#3/4/2005 6:07:08 PM#)
End Function

Public Function Case_WeekdayDefault() As Variant
    Case_WeekdayDefault = Weekday(#3/4/2005#)
End Function

Public Function Case_WeekdayMonday() As Variant
    Case_WeekdayMonday = Weekday(#3/4/2005#, vbMonday)
End Function

Public Function Case_WeekdaySaturday() As Variant
    Case_WeekdaySaturday = Weekday(#3/4/2005#, 7)
End Function

Public Function Case_WeekdayZeroDate() As Variant
    Case_WeekdayZeroDate = Weekday(0)
End Function

Public Function Case_YearOfNumber() As Variant
    Case_YearOfNumber = Year(40000)
End Function

Public Function Case_YearOfString() As Variant
    Case_YearOfString = Year("2001-05-06")
End Function

Public Function Case_MonthOfNull() As Variant
    Case_MonthOfNull = IsNull(Month(Null))
End Function

Public Function Case_HourOfFraction() As Variant
    Case_HourOfFraction = Hour(0.75)
End Function

Public Function Case_SecondRounding() As Variant
    Case_SecondRounding = Second(1.5 / 86400)
End Function

Public Function Case_SecondRoundingUp() As Variant
    Case_SecondRoundingUp = Second(0.9999999)
End Function

Public Function Case_DayOfNegative() As Variant
    Case_DayOfNegative = Day(-1)
End Function

Public Function Case_DateSubtract() As Variant
    Case_DateSubtract = #3/1/2024# - #2/1/2024#
End Function

Public Function Case_DatePlusNumber() As Variant
    Case_DatePlusNumber = #2/28/2024# + 1
End Function

Public Function Case_DatePlusFraction() As Variant
    Case_DatePlusFraction = #1/1/2024# + 0.5
End Function

Public Function Case_DateMinusNumber() As Variant
    Case_DateMinusNumber = #1/1/2024# - 1.25
End Function

Public Function Case_DateCompare() As Variant
    Case_DateCompare = #1/1/2024# < #1/2/2024#
End Function

Public Function Case_DateEqualsNumber() As Variant
    Case_DateEqualsNumber = #1/1/1900# = 2
End Function

Public Function Case_DateTimesTwo() As Variant
    Case_DateTimesTwo = #1/2/1900# * 2
End Function

Public Function Case_DateIntPart() As Variant
    Case_DateIntPart = Int(#1/1/2024 6:00 PM#)
End Function

Public Function Case_DateFixNegative() As Variant
    Case_DateFixNegative = Fix(CDate(-1.5))
End Function

Public Function Case_DateToLong() As Variant
    Case_DateToLong = CLng(#1/1/2024#)
End Function

Public Function Case_DateToDouble() As Variant
    Case_DateToDouble = CDbl(#1/1/2024 12:00:00 PM#)
End Function

Public Function Case_DateFromDouble() As Variant
    Case_DateFromDouble = CDate(45292.25)
End Function

Public Function Case_DateZero() As Variant
    Case_DateZero = CDate(0)
End Function

Public Function Case_DateNegative() As Variant
    Case_DateNegative = CDate(-1)
End Function

Public Function Case_DateNegativeFraction() As Variant
    Case_DateNegativeFraction = CDate(-1.25)
End Function

Public Function Case_DateTimeOnly() As Variant
    Case_DateTimeOnly = CDate(0.5)
End Function

Public Function Case_CDateIso() As Variant
    Case_CDateIso = CDate("2024-02-29")
End Function

Public Function Case_CDateUS() As Variant
    Case_CDateUS = CDate("2/29/2024")
End Function

Public Function Case_CDateText() As Variant
    Case_CDateText = CDate("February 29, 2024")
End Function

Public Function Case_CDateShortMonth() As Variant
    Case_CDateShortMonth = CDate("29 Feb 2024")
End Function

Public Function Case_CDateTime() As Variant
    Case_CDateTime = CDate("13:45")
End Function

Public Function Case_CDateTimeAmPm() As Variant
    Case_CDateTimeAmPm = CDate("1:45 PM")
End Function

Public Function Case_CDateDateTime() As Variant
    Case_CDateDateTime = CDate("2024-02-29 13:45:10")
End Function

Public Function Case_CDateTwoDigitYear() As Variant
    Case_CDateTwoDigitYear = CDate("1/2/49")
End Function

Public Function Case_CDateTwoDigitYear50() As Variant
    Case_CDateTwoDigitYear50 = CDate("1/2/50")
End Function

Public Function Case_CDateBad() As Variant
    Case_CDateBad = CDate("2024-02-30")
End Function

Public Function Case_CDateNumericText() As Variant
    Case_CDateNumericText = CDate("45292")
End Function

Public Function Case_CDateDayFirst() As Variant
    Case_CDateDayFirst = CDate("31/1/2024")
End Function

Public Function Case_CDateMonthName() As Variant
    Case_CDateMonthName = CDate("Jan 2024")
End Function

Public Function Case_CDateDotted() As Variant
    Case_CDateDotted = CDate("2024.02.03")
End Function

Public Function Case_DateAddDays() As Variant
    Case_DateAddDays = #1/31/2024# + 30
End Function

Public Function Case_DateStrConcat() As Variant
    Case_DateStrConcat = "d:" & #1/2/2003#
End Function

Public Function Case_DateStrTime() As Variant
    Case_DateStrTime = "t:" & #1:02:03 PM#
End Function

Public Function Case_DateStrMidnight() As Variant
    Case_DateStrMidnight = "m:" & CDate(1)
End Function

Public Function Case_DateStrBoth() As Variant
    Case_DateStrBoth = "b:" & #1/2/2003 4:05:06 AM#
End Function

Public Function Case_DateYear1899() As Variant
    Case_DateYear1899 = #12/30/1899#
End Function

Public Function Case_DateYear100() As Variant
    Case_DateYear100 = #1/1/100#
End Function

Public Function Case_DateMax() As Variant
    Case_DateMax = #12/31/9999#
End Function

Public Function Case_DateOverflow() As Variant
    Case_DateOverflow = #12/31/9999# + 1
End Function

Public Function Case_DateValueText() As Variant
    Case_DateValueText = CDbl(CDate("12/30/1899"))
End Function

Public Function Case_AssignDoubleToInt() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 2.5
    R = i
    Case_AssignDoubleToInt = R
End Function

Public Function Case_AssignDoubleToIntOdd() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 3.5
    R = i
    Case_AssignDoubleToIntOdd = R
End Function

Public Function Case_AssignStringToLong() As Variant
    Dim R As Variant
    Dim n As Long
    n = " 12 "
    R = n
    Case_AssignStringToLong = R
End Function

Public Function Case_AssignBadStringToLong() As Variant
    Dim R As Variant
    Dim n As Long
    n = "x"
    R = n
    Case_AssignBadStringToLong = R
End Function

Public Function Case_AssignBoolToLong() As Variant
    Dim R As Variant
    Dim n As Long
    n = True
    R = n
    Case_AssignBoolToLong = R
End Function

Public Function Case_AssignLongToBool() As Variant
    Dim R As Variant
    Dim b As Boolean
    b = 5
    R = b
    Case_AssignLongToBool = R
End Function

Public Function Case_AssignStringToBool() As Variant
    Dim R As Variant
    Dim b As Boolean
    b = "false"
    R = b
    Case_AssignStringToBool = R
End Function

Public Function Case_AssignNumberStringToBool() As Variant
    Dim R As Variant
    Dim b As Boolean
    b = "0"
    R = b
    Case_AssignNumberStringToBool = R
End Function

Public Function Case_AssignDateToString() As Variant
    Dim R As Variant
    Dim s As String
    s = #1/2/2003#
    R = s
    Case_AssignDateToString = R
End Function

Public Function Case_AssignDoubleToString() As Variant
    Dim R As Variant
    Dim s As String
    s = 1 / 3
    R = s
    Case_AssignDoubleToString = R
End Function

Public Function Case_AssignBoolToString() As Variant
    Dim R As Variant
    Dim s As String
    s = True
    R = s
    Case_AssignBoolToString = R
End Function

Public Function Case_AssignNullToString() As Variant
    Dim R As Variant
    Dim s As String
    s = Null
    R = s
    Case_AssignNullToString = R
End Function

Public Function Case_AssignEmptyToLong() As Variant
    Dim R As Variant
    Dim n As Long
    n = 5
    n = Empty
    R = n
    Case_AssignEmptyToLong = R
End Function

Public Function Case_AssignEmptyToString() As Variant
    Dim R As Variant
    Dim s As String
    s = "a"
    s = Empty
    R = "[" & s & "]"
    Case_AssignEmptyToString = R
End Function

Public Function Case_AssignOverflowByte() As Variant
    Dim R As Variant
    Dim b As Byte
    b = 256
    R = b
    Case_AssignOverflowByte = R
End Function

Public Function Case_AssignNegativeByte() As Variant
    Dim R As Variant
    Dim b As Byte
    b = -1
    R = b
    Case_AssignNegativeByte = R
End Function

Public Function Case_AssignRoundByte() As Variant
    Dim R As Variant
    Dim b As Byte
    b = 254.5
    R = b
    Case_AssignRoundByte = R
End Function

Public Function Case_AssignSingle() As Variant
    Dim R As Variant
    Dim s As Single
    s = 0.1
    R = s
    Case_AssignSingle = R
End Function

Public Function Case_AssignSingleToDouble() As Variant
    Dim R As Variant
    Dim s As Single, d As Double
    s = 0.1
    d = s
    R = d
    Case_AssignSingleToDouble = R
End Function

Public Function Case_AssignCurrencyRound() As Variant
    Dim R As Variant
    Dim c As Currency
    c = 1.23456
    R = c
    Case_AssignCurrencyRound = R
End Function

Public Function Case_AssignCurrencyBanker() As Variant
    Dim R As Variant
    Dim c As Currency
    c = 0.00005
    R = c
    Case_AssignCurrencyBanker = R
End Function

Public Function Case_AssignCurrencyBankerOdd() As Variant
    Dim R As Variant
    Dim c As Currency
    c = 0.00015
    R = c
    Case_AssignCurrencyBankerOdd = R
End Function

Public Function Case_AssignDateFromString() As Variant
    Dim R As Variant
    Dim d As Date
    d = "2003-01-02"
    R = d
    Case_AssignDateFromString = R
End Function

Public Function Case_AssignDateFromNumber() As Variant
    Dim R As Variant
    Dim d As Date
    d = 2.5
    R = d
    Case_AssignDateFromNumber = R
End Function

Public Function Case_AssignVariantKeepsType() As Variant
    Dim R As Variant
    Dim v As Variant
    v = CInt(3)
    R = TypeName(v)
    Case_AssignVariantKeepsType = R
End Function

Public Function Case_AssignVariantThenCompare() As Variant
    Dim R As Variant
    Dim v As Variant
    v = "c"
    R = (v = 3)
    Case_AssignVariantThenCompare = R
End Function

Public Function Case_AssignVariantNumberString() As Variant
    Dim R As Variant
    Dim v As Variant
    v = "10"
    R = (v > 9)
    Case_AssignVariantNumberString = R
End Function

Public Function Case_AssignTypedStringCompare() As Variant
    Dim R As Variant
    Dim s As String
    s = "10"
    R = (s > 9)
    Case_AssignTypedStringCompare = R
End Function

Public Function Case_AssignLongLongMax() As Variant
    Dim R As Variant
    Dim n As LongLong
    n = 9223372036854775807^
    R = n
    Case_AssignLongLongMax = R
End Function

Public Function Case_AssignIntegerMin() As Variant
    Dim R As Variant
    Dim i As Integer
    i = -32768
    R = i
    Case_AssignIntegerMin = R
End Function

Public Function Case_AssignIntegerOverflow() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 32768
    R = i
    Case_AssignIntegerOverflow = R
End Function

Public Function Case_AssignLongFromCurrency() As Variant
    Dim R As Variant
    Dim n As Long
    n = 2.5@
    R = n
    Case_AssignLongFromCurrency = R
End Function

Public Function Case_AssignStringFromSingle() As Variant
    Dim R As Variant
    Dim s As String
    s = CSng(1 / 3)
    R = s
    Case_AssignStringFromSingle = R
End Function

Public Function Case_AssignStringFromCurrency() As Variant
    Dim R As Variant
    Dim s As String
    s = CCur(1.5)
    R = s
    Case_AssignStringFromCurrency = R
End Function

Public Function Case_AssignErrorToVariant() As Variant
    Dim R As Variant
    Dim v As Variant
    v = CVErr(2007)
    R = CStr(v)
    Case_AssignErrorToVariant = R
End Function

Public Function Case_AssignErrorToLong() As Variant
    Dim R As Variant
    Dim n As Long
    n = CVErr(5)
    R = n
    Case_AssignErrorToLong = R
End Function

Public Function Case_IntegerNot() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 5
    R = Not i
    Case_IntegerNot = R
End Function

Public Function Case_IntegerNotType() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 5
    R = TypeName(Not i)
    Case_IntegerNotType = R
End Function

Public Function Case_ByteNot() As Variant
    Dim R As Variant
    Dim b As Byte
    b = 5
    R = (Not b) & "|" & TypeName(Not b)
    Case_ByteNot = R
End Function

Public Function Case_BoolNot() As Variant
    Dim R As Variant
    R = (Not True) & "|" & TypeName(Not False)
    Case_BoolNot = R
End Function

Public Function Case_DoubleNot() As Variant
    Dim R As Variant
    R = (Not 2.5) & "|" & TypeName(Not 2.5)
    Case_DoubleNot = R
End Function

Public Function Case_StringNot() As Variant
    Dim R As Variant
    R = (Not "3") & "|" & TypeName(Not "3")
    Case_StringNot = R
End Function

Public Function Case_NullNot() As Variant
    Dim R As Variant
    R = IsNull(Not Null)
    Case_NullNot = R
End Function

Public Function Case_EmptyNot() As Variant
    Dim R As Variant
    R = (Not Empty) & "|" & TypeName(Not Empty)
    Case_EmptyNot = R
End Function

Public Function Case_IntegerAndMixed() As Variant
    Dim R As Variant
    Dim i As Integer
    i = -1
    R = (i And 65535) & "|" & TypeName(i And 65535)
    Case_IntegerAndMixed = R
End Function

Public Function Case_IntegerOrByte() As Variant
    Dim R As Variant
    Dim i As Integer, b As Byte
    i = 256
    b = 3
    R = (i Or b) & "|" & TypeName(i Or b)
    Case_IntegerOrByte = R
End Function

Public Function Case_IntegerXorSelf() As Variant
    Dim R As Variant
    Dim i As Integer
    i = 21845
    R = i Xor -1
    Case_IntegerXorSelf = R
End Function

Public Function Case_EqvImp() As Variant
    Dim R As Variant
    R = (5 Eqv 3) & "|" & (5 Imp 3) & "|" & (True Imp False) & "|" & (Null Imp True) & "|" & IsNull(Null Eqv True)
    Case_EqvImp = R
End Function

Public Function Case_AndNullFalse() As Variant
    Dim R As Variant
    R = (Null And False) & "|" & IsNull(Null And True) & "|" & (Null Or True) & "|" & IsNull(Null Or False)
    Case_AndNullFalse = R
End Function

Public Function Case_AndDouble() As Variant
    Dim R As Variant
    R = (6.5 And 3) & "|" & TypeName(6.5 And 3)
    Case_AndDouble = R
End Function

Public Function Case_ModFloat() As Variant
    Dim R As Variant
    R = 5.5 Mod 2
    Case_ModFloat = R
End Function

Public Function Case_ModFloatRound() As Variant
    Dim R As Variant
    R = 6.5 Mod 4 & "|" & 7.5 Mod 4
    Case_ModFloatRound = R
End Function

Public Function Case_ModNegativeFloat() As Variant
    Dim R As Variant
    R = -5.5 Mod 2
    Case_ModNegativeFloat = R
End Function

Public Function Case_ModTypeName() As Variant
    Dim R As Variant
    R = TypeName(5.5 Mod 2) & "|" & TypeName(CInt(5) Mod CInt(2)) & "|" & TypeName(CByte(5) Mod CByte(2))
    Case_ModTypeName = R
End Function

Public Function Case_ModString() As Variant
    Dim R As Variant
    R = "7" Mod "4"
    Case_ModString = R
End Function

Public Function Case_ModByZero() As Variant
    Dim R As Variant
    R = 5 Mod 0
    Case_ModByZero = R
End Function

Public Function Case_ModByHalf() As Variant
    Dim R As Variant
    R = 5 Mod 0.4
    Case_ModByHalf = R
End Function

Public Function Case_IntDivFloat() As Variant
    Dim R As Variant
    R = 7.5 \ 2 & "|" & 8.5 \ 2 & "|" & -7.5 \ 2
    Case_IntDivFloat = R
End Function

Public Function Case_IntDivTypeName() As Variant
    Dim R As Variant
    R = TypeName(7.5 \ 2) & "|" & TypeName(CInt(7) \ CInt(2))
    Case_IntDivTypeName = R
End Function

Public Function Case_StaticCounter() As Variant
    Dim R As Variant
    R = StaticTick() & StaticTick() & StaticTick()
    Case_StaticCounter = R
End Function

Public Function Case_StaticProcCounter() As Variant
    Dim R As Variant
    R = StaticAll() & StaticAll()
    Case_StaticProcCounter = R
End Function

Public Function Case_StaticSurvivesError() As Variant
    Dim R As Variant
    On Error Resume Next
    R = StaticFail(False) & StaticFail(True) & "|" & StaticFail(False)
    Case_StaticSurvivesError = R
End Function
