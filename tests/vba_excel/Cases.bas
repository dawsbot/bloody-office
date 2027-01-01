Attribute VB_Name = "Cases"
' Object model cases compared between desktop Excel and the Sheets VBA
' interpreter. Each Function Checknnn runs in a fresh one-sheet workbook and
' returns text; scripts/verify-vba-excel.py records Excel's answers in
' expected.tsv and the native test replays every case.

Function Helper(x)
    Helper = x * 3
End Function

Function Check001()
    Range("A1").Value = 5
    Check001 = D(Range("A1").Value) & " " & D(Range("A1").Value2) & " " & Range("A1").Text
End Function

Function Check002()
    Range("A1").Value = "12"
    Range("A2").Value = "00123"
    Range("A3").Value = "-5"
    Range("A4").Value = " 42 "
    Check002 = D(Range("A1").Value) & " " & D(Range("A2").Value) & " " & D(Range("A3").Value) & " " & D(Range("A4").Value)
End Function

Function Check003()
    Range("A1").Value = "abc"
    Range("A2").Value = "TRUE"
    Range("A3").Value = "false"
    Check003 = D(Range("A1").Value) & " " & D(Range("A2").Value) & " " & D(Range("A3").Value)
End Function

Function Check004()
    Range("A1").Value = "1/2/2020"
    Check004 = D(Range("A1").Value) & " " & D(Range("A1").Value2) & " " & Range("A1").NumberFormat & " " & Range("A1").Text
End Function

Function Check005()
    Range("A1").Value = "$1,234.50"
    Check005 = TypeName(Range("A1").Value) & " " & D(Range("A1").Value2) & " " & Range("A1").NumberFormat & " " & Range("A1").Text
End Function

Function Check006()
    Range("A1").Value = "10%"
    Range("A2").Value = "1e3"
    Range("A3").Value = "1,500"
    Check006 = D(Range("A1").Value) & " " & Range("A1").NumberFormat & " " & D(Range("A2").Value) & " " & Range("A2").NumberFormat & " " & D(Range("A3").Value) & " " & Range("A3").NumberFormat
End Function

Function Check007()
    Range("A1").Value = "'007"
    Check007 = D(Range("A1").Value) & " " & D(Range("A1").Formula) & " " & Range("A1").Text
End Function

Function Check008()
    Range("A1").Formula = "=1/0"
    Range("A2").Value = CVErr(xlErrNA)
    Check008 = D(Range("A1").Value) & " " & Range("A1").Text & " " & D(Range("A2").Value) & " " & Range("A2").Text & " " & IsError(Range("A1").Value)
End Function

Function Check009()
    Range("A1").Value = 5
    Range("A1").ClearContents
    Check009 = D(Range("A1").Value) & " " & IsEmpty(Range("A1").Value) & " " & D(Range("A1").Formula) & " [" & Range("A1").Text & "]"
End Function

Function Check010()
    Range("A1").Value = DateSerial(2024, 3, 15)
    Check010 = D(Range("A1").Value) & " " & D(Range("A1").Value2) & " " & Range("A1").NumberFormat
End Function

Function Check011()
    Range("A1").Value = TimeSerial(13, 30, 0)
    Range("A2").Value = DateSerial(2024, 3, 15) + TimeSerial(6, 0, 0)
    Check011 = D(Range("A1").Value) & " " & Range("A1").NumberFormat & " " & D(Range("A2").Value2) & " " & Range("A2").NumberFormat
End Function

Function Check012()
    Range("A1").Value = CCur(12.5)
    Check012 = TypeName(Range("A1").Value) & " " & Range("A1").NumberFormat & " " & D(Range("A1").Value2)
End Function

Function Check013()
    Range("A1").Value = True
    Range("A2").Value = False
    Check013 = D(Range("A1").Value) & " " & Range("A1").Text & " " & D(Range("A2").Value) & " " & D(Range("A1").Formula)
End Function

Function Check014()
    Range("A1").Value = 0.1 + 0.2
    Check014 = D(Range("A1").Value) & " " & (Range("A1").Value = 0.1 + 0.2) & " " & D(Range("A1").Formula)
End Function

Function Check015()
    Range("A1").Value = "(5)"
    Range("A2").Value = "3:45"
    Check015 = D(Range("A1").Value) & " " & D(Range("A2").Value2) & " " & Range("A2").NumberFormat
End Function

Function Check016()
    Range("A1").Formula = "=A2+1"
    Range("B1").Value = 5
    Check016 = D(Range("A1").Value) & " " & D(Range("B1").Formula) & " " & D(Range("A1").Formula) & " " & Range("A1").HasFormula & Range("B1").HasFormula
End Function

Function Check017()
    Range("A1").Value = 1
    Range("B1").Formula = "=A1*2"
    Check017 = D(Range("A1:B1").HasFormula) & " " & D(Range("C1:D1").HasFormula) & " " & D(Range("B1").HasFormula)
End Function

Function Check018()
    Range("C3").Formula = "=A1+B2+$A$1+A$1+C3:D4"
    Check018 = Range("C3").FormulaR1C1
End Function

Function Check019()
    Range("B2").FormulaR1C1 = "=R1C1*2+RC[-1]+R[1]C"
    Range("A1").Value = 4
    Check019 = Range("B2").Formula & " " & D(Range("B2").Value)
End Function

Function Check020()
    Range("A1:B2").Value = 7
    Check020 = Application.WorksheetFunction.Sum(Range("A1:B2")) & " " & D(Range("A1:B2").Value)
End Function

Function Check021()
    Dim a(1 To 2, 1 To 3)
    a(1, 1) = 1: a(1, 2) = "b": a(1, 3) = 2.5
    a(2, 1) = "=A1*10": a(2, 2) = Empty: a(2, 3) = False
    Range("A1:C2").Value = a
    Check021 = D(Range("A1:C2").Value) & " " & Range("A2").Formula
End Function

Function Check022()
    Range("A1:C1").Value = Array(7, 8, 9)
    Range("A3:C4").Value = Array("x", "y", "z")
    Check022 = D(Range("A1:C1").Value) & " " & D(Range("A3:C4").Value)
End Function

Function Check023()
    Range("A1:D1").Value = Array(1, 2)
    Range("A3:A5").Value = Application.Transpose(Array(4, 5, 6))
    Check023 = D(Range("A1:D1").Value) & " " & D(Range("A3:A5").Value)
End Function

Function Check024()
    Range("A1").Value = Array(3, 4)
    Range("B1:C1").Value = "q"
    Check024 = D(Range("A1").Value) & " " & D(Range("B1:C1").Value)
End Function

Function Check025()
    Range("A1:A3").Formula = "=ROW()*2"
    Range("B1:B3").Formula = "=A1+1"
    Check025 = Range("B3").Formula & " " & D(Range("B1:B3").Value)
End Function

Function Check026()
    Check026 = Cells(2, 3).Address & " " & Cells(5).Address & " " & Cells(16385).Address & " " & Cells(1, "C").Address
End Function

Function Check027()
    With Range("B2:D4")
        Check027 = .Cells(2, 2).Address & " " & .Cells(5).Address & " " & .Item(1, 1).Address & " " & .Range("B2").Address & " " & .Cells(4, 1).Address
    End With
End Function

Function Check028()
    Check028 = Range("B2:D4")(2).Address & " " & Range("B2:D4")(2, 3).Address & " " & Range("B2:D4").Cells(0, 0).Address
End Function

Function Check029()
    Check029 = Rows.Count & " " & Columns.Count & " " & Range("A1:C3").Rows.Count & " " & Range("A1:C3").Columns.Count & " " & Range("A1:C3").Count
End Function

Function Check030()
    Check030 = Range("A1:C3").Rows(2).Address & " " & Range("A1:C3").Columns(3).Address & " " & Columns("B").Address & " " & Rows("2:3").Address & " " & Columns(4).Address & " " & Columns("B:D").Address
End Function

Function Check031()
    Check031 = Range("B2").EntireRow.Address & " " & Range("B2").EntireColumn.Address & " " & Range("B2:C3").EntireRow.Address & " " & Cells.Address
End Function

Function Check032()
    Check032 = Range("C3").Address(False, False) & " " & Range("C3").Address(True, False) & " " & Range("C3").Address(False, True) & " " & Range("C3:D4").Address(RowAbsolute:=False)
End Function

Function Check033()
    Check033 = Range("C3").Address(ReferenceStyle:=xlR1C1) & " " & Range("C3:D4").Address(False, False, xlR1C1, , Range("A1")) & " " & Range("A:B").Address(ReferenceStyle:=xlR1C1)
End Function

Function Check034()
    Check034 = Range("C3").Offset(-1, -1).Address & " " & Range("C3").Offset(0, 0).Address & " " & Range("C3").Resize(3).Address & " " & Range("C3").Resize(, 2).Address & " " & Range("C3:D4").Offset(1, 1).Address
End Function

Function Check035()
    On Error Resume Next
    Dim s
    s = Range("A1").Offset(-1, 0).Address
    Check035 = Err.Number
    Err.Clear
    s = Range("A1").Resize(0, 1).Address
    Check035 = Check035 & " " & Err.Number
End Function

Function Check036()
    Range("A1:A3").Value = 1
    Range("A6").Value = 1
    Range("C1:E1").Value = 1
    Check036 = Range("A1").End(xlDown).Row & " " & Range("A3").End(xlDown).Row & " " & Range("A6").End(xlDown).Row & " " & Range("A4").End(xlUp).Row & " " & Range("C1").End(xlToRight).Column & " " & Range("E1").End(xlToLeft).Column & " " & Range("F1").End(xlToLeft).Column
End Function

Function Check037()
    Check037 = Cells(Rows.Count, 1).End(xlUp).Row & " " & Cells(1, Columns.Count).End(xlToLeft).Column & " " & Range("A1").End(xlDown).Row & " " & Range("A1").End(xlToRight).Column
End Function

Function Check038()
    Range("A1:B3").Value = 1
    Range("C4").Value = 1
    Range("E1").Value = 1
    Check038 = Range("A1").CurrentRegion.Address & " " & Range("E1").CurrentRegion.Address & " " & Range("G7").CurrentRegion.Address
End Function

Function Check039()
    Range("B2").Value = 1
    Range("D5").Value = 2
    Check039 = ActiveSheet.UsedRange.Address & " " & Range("D5").SpecialCells(xlCellTypeLastCell).Address
End Function

Function Check040()
    Check040 = ActiveSheet.UsedRange.Address & " " & ActiveSheet.UsedRange.Count
End Function

Function Check041()
    Check041 = Range("A:A").Count & " " & Columns("A").Count & " " & Rows(1).Count & " " & Range("1:1").Count & " " & Range("A:B").Columns.Count
End Function

Function Check042()
    Dim c, s
    Range("A1:B2").Value = Array(1, 2)
    Range("A2").Value = 3
    For Each c In Range("A1:B2")
        s = s & c.Address(False, False) & "=" & c.Value & ";"
    Next
    Check042 = s
End Function

Function Check043()
    Dim r, s
    For Each r In Range("A1:C3").Rows
        s = s & r.Address(False, False) & ";"
    Next
    For Each r In Range("A1:C2").Columns
        s = s & r.Address(False, False) & ";"
    Next
    Check043 = s
End Function

Function Check044()
    Check044 = Worksheets.Count & " " & Sheets(1).Name & " " & ActiveSheet.Name & " " & ActiveSheet.Index & " " & ThisWorkbook.Worksheets.Count
End Function

Function Check045()
    Dim ws
    Set ws = Worksheets.Add
    Check045 = ws.Name & " " & Worksheets.Count & " " & ActiveSheet.Name & " " & Worksheets(1).Name & " " & Worksheets(2).Name
End Function

Function Check046()
    Worksheets.Add After:=Worksheets(Worksheets.Count)
    Worksheets.Add Before:=Worksheets(1)
    Dim ws, s
    For Each ws In Worksheets
        s = s & ws.Name & ws.Index & ";"
    Next
    Check046 = s & ActiveSheet.Name
End Function

Function Check047()
    On Error Resume Next
    ActiveSheet.Name = "Data"
    Dim s
    s = ActiveSheet.Name
    ActiveSheet.Name = "a/b"
    s = s & " " & Err.Number
    Err.Clear
    Worksheets.Add
    ActiveSheet.Name = "data"
    s = s & " " & Err.Number & " " & ActiveSheet.Name
    Check047 = s
End Function

Function Check048()
    Application.DisplayAlerts = False
    Worksheets.Add After:=Worksheets(1)
    Worksheets(1).Range("A1").Value = 5
    Worksheets(1).Delete
    Application.DisplayAlerts = True
    Check048 = Worksheets.Count & " " & ActiveSheet.Name & " " & D(Range("A1").Value)
End Function

Function Check049()
    On Error Resume Next
    Application.DisplayAlerts = False
    ActiveSheet.Delete
    Check049 = Err.Number & " " & Worksheets.Count
    Application.DisplayAlerts = True
End Function

Function Check050()
    Range("A1").Value = 9
    Worksheets(1).Copy After:=Worksheets(1)
    Check050 = Worksheets.Count & " " & Worksheets(2).Name & " " & ActiveSheet.Name & " " & Worksheets(2).Range("A1").Value
End Function

Function Check051()
    On Error Resume Next
    Worksheets.Add After:=Worksheets(1)
    Worksheets(1).Visible = xlSheetHidden
    Dim s
    s = Worksheets(1).Visible & " " & ActiveSheet.Name
    Worksheets(2).Visible = False
    s = s & " " & Err.Number
    Worksheets(1).Visible = True
    Check051 = s & " " & Worksheets(1).Visible
End Function

Function Check052()
    Worksheets.Add After:=Worksheets(1)
    Worksheets(1).Range("A1").Value = 2
    Worksheets(2).Range("A1").Formula = "=Sheet1!A1*3"
    Worksheets(1).Name = "Data"
    Check052 = Worksheets(2).Range("A1").Formula & " " & Worksheets(2).Range("A1").Value
End Function

Function Check053()
    On Error Resume Next
    Dim s
    s = Worksheets("sheet1").Name
    s = s & " " & Worksheets("Nope").Name
    Check053 = s & " " & Err.Number & " " & Err.Description
End Function

Function Check054()
    Check054 = TypeName(Range("A1")) & " " & TypeName(ActiveSheet) & " " & TypeName(ActiveWorkbook) & " " & TypeName(Application) & " " & TypeName(Worksheets) & " " & TypeName(WorksheetFunction) & " " & TypeName(Range("A1").Font) & " " & TypeName(Range("A1").Interior) & " " & TypeName(Range("A1").Rows)
End Function

Function Check055()
    Dim ws As Worksheet, r As Range
    Set ws = ActiveSheet
    Set r = ws.Range("A1")
    Check055 = (ws Is Worksheets(1)) & " " & (TypeOf r Is Range) & " " & r.Worksheet.Name & " " & r.Parent.Name & " " & (ws.Parent Is ThisWorkbook)
End Function

Function Check056()
    Range("B2:C3").Select
    Dim s
    s = Selection.Address & " " & ActiveCell.Address
    Range("C3").Activate
    s = s & " " & Selection.Address & " " & ActiveCell.Address
    Range("E5").Activate
    Check056 = s & " " & Selection.Address & " " & ActiveCell.Address
End Function

Function Check057()
    On Error Resume Next
    Worksheets.Add After:=Worksheets(1)
    Worksheets(1).Range("A1").Select
    Check057 = Err.Number & " " & ActiveSheet.Name
End Function

Function Check058()
    Range("B2").Select
    ActiveCell.Offset(1, 0).Select
    ActiveCell.Value = "here"
    Check058 = Selection.Address & " " & Range("B3").Value
End Function

Function Check059()
    Dim s
    Application.ScreenUpdating = False
    s = Application.ScreenUpdating
    Application.ScreenUpdating = True
    Application.EnableEvents = False
    s = s & " " & Application.EnableEvents
    Application.EnableEvents = True
    s = s & " " & Application.Name
    Check059 = s
End Function

Function Check060()
    Range("A1").Value = 1
    Range("B1").Formula = "=A1*2"
    Application.Calculation = xlCalculationManual
    Range("A1").Value = 5
    Dim s
    s = Range("B1").Value & " " & (Application.Calculation = xlCalculationManual)
    Range("C1").Formula = "=A1+1"
    s = s & " " & Range("C1").Value
    Application.Calculate
    s = s & " " & Range("B1").Value
    Application.Calculation = xlCalculationAutomatic
    Check060 = s
End Function

Function Check061()
    Application.StatusBar = "Working"
    Dim s
    s = Application.StatusBar
    Application.StatusBar = False
    Check061 = s & " " & D(Application.StatusBar)
End Function

Function Check062()
    Range("A1:A4").Value = Application.Transpose(Array(1, 5, 3, "x"))
    With WorksheetFunction
        Check062 = .Sum(Range("A1:A4")) & " " & .Max(Range("A1:A4")) & " " & .Min(Range("A1:A4")) & " " & .Average(Range("A1:A4")) & " " & .CountA(Range("A1:A4")) & " " & .Count(Range("A1:A4"))
    End With
End Function

Function Check063()
    Range("A1:B3").Value = Array("k", 0)
    Range("A1:A3").Value = Application.Transpose(Array("a", "b", "c"))
    Range("B1:B3").Value = Application.Transpose(Array(10, 20, 30))
    Check063 = D(WorksheetFunction.VLookup("b", Range("A1:B3"), 2, False)) & " " & D(WorksheetFunction.Match("c", Range("A1:A3"), 0)) & " " & D(WorksheetFunction.Index(Range("A1:B3"), 3, 2))
End Function

Function Check064()
    On Error Resume Next
    Range("A1:A3").Value = 1
    Dim v
    v = WorksheetFunction.Match(9, Range("A1:A3"), 0)
    Check064 = E()
    Err.Clear
    v = WorksheetFunction.VLookup(9, Range("A1:A3"), 1, False)
    Check064 = Check064 & " | " & E()
End Function

Function Check065()
    Range("A1:A3").Value = 1
    Check065 = D(Application.Match(9, Range("A1:A3"), 0)) & " " & D(Application.VLookup(9, Range("A1:A3"), 1, False)) & " " & D(Application.Match(1, Range("A1:A3"), 0))
End Function

Function Check066()
    Range("A1:A4").Value = Application.Transpose(Array(1, 2, 3, 4))
    Check066 = WorksheetFunction.CountIf(Range("A1:A4"), ">2") & " " & WorksheetFunction.SumIf(Range("A1:A4"), "<=2") & " " & WorksheetFunction.SumProduct(Range("A1:A4"), Range("A1:A4"))
End Function

Function Check067()
    Range("A1:A3").Value = Application.Transpose(Array(1, 2, 3))
    Check067 = D(WorksheetFunction.Transpose(Range("A1:A3"))) & " " & D(WorksheetFunction.Transpose(Array(1, 2)))
End Function

Function Check068()
    Range("A1:B2").Value = 2
    Check068 = TypeName(WorksheetFunction.Index(Range("A1:B2"), 2, 1)) & " " & D(WorksheetFunction.MMult(Range("A1:B2"), Range("A1:B2")))
End Function

Function Check069()
    With WorksheetFunction
        Check069 = .Text(0.5, "0%") & " " & .Round(2.345, 2) & " " & .RoundUp(2.341, 1) & " " & .Power(2, 10) & " " & .Proper("hello world") & " " & .Norm_S_Dist(0, True)
    End With
End Function

Function Check070()
    Check070 = WorksheetFunction.Sum(Array(1, 2, 3)) & " " & Application.Sum(Array(1, 2), 3) & " " & WorksheetFunction.Max(4, 9, 2) & " " & WorksheetFunction.Sum(1, True)
End Function

Function Check071()
    On Error Resume Next
    Dim v
    v = WorksheetFunction.Average(Range("A1:A3"))
    Check071 = E() & " | " & D(Application.Average(Range("A1:A3")))
End Function

Function Check072()
    Range("A1:A3").Value = Application.Transpose(Array(1, 2, 3))
    Check072 = D(Evaluate("1+2")) & " " & D(Evaluate("SUM(A1:A3)")) & " " & D([A2]) & " " & Evaluate("A1").Address & " " & TypeName(Evaluate("A1:A2")) & " " & D(Application.Evaluate("=A3*2"))
End Function

Function Check073()
    Check073 = D(Evaluate("{1,2,3}")) & " " & D(Evaluate("{1;2}")) & " " & D(Evaluate("ROW(1:3)"))
End Function

Function Check074()
    Check074 = D(Evaluate("1/0")) & " " & D(Evaluate("NOPE()")) & " " & D(Evaluate("""a""&""b"""))
End Function

Function Check075()
    [A1] = 5
    [B1].Value = 6
    Check075 = [A1:B1].Count & " " & [A1] + [B1] & " " & [SUM(A1:B1)]
End Function

Function Check076()
    Check076 = Application.Run("Helper", 2) & " " & Application.Run("Cases.Helper", 5)
End Function

Function Check077()
    Check077 = Intersect(Range("A1:C3"), Range("B2:D5")).Address & " " & (Intersect(Range("A1"), Range("C3")) Is Nothing) & " " & Union(Range("A1"), Range("A2")).Address & " " & Union(Range("A1"), Range("C3")).Address & " " & Union(Range("A1"), Range("C3")).Areas.Count & " " & Application.Intersect(Rows(2), Columns(3)).Address
End Function

Function Check078()
    Range("A1:B2,D4").Value = 1
    Check078 = Range("A1:B2,D4").Address & " " & Range("A1:B2,D4").Areas.Count & " " & Range("A1:B2,D4").Count & " " & Application.Sum(Range("A1:D4"))
End Function

Function Check079()
    Range("A1:A3").Value = Application.Transpose(Array(1, 2, 3))
    Range("B1").Formula = "=SUM(A1:A3)"
    Range("B1").Copy Destination:=Range("C2")
    Range("A1:A3").Copy Range("E1")
    Check079 = Range("C2").Formula & " " & D(Range("C2").Value) & " " & D(Range("E1:E3").Value)
End Function

Function Check080()
    Range("A1").Value = 5
    Range("A1").NumberFormat = "0.00"
    Range("A1").Font.Bold = True
    Range("A1").ClearContents
    Dim s
    s = Range("A1").NumberFormat & " " & Range("A1").Font.Bold
    Range("A1").Clear
    Check080 = s & " " & Range("A1").NumberFormat & " " & Range("A1").Font.Bold
End Function

Function Check081()
    Range("A1:A3").Value = Application.Transpose(Array(1, 2, 3))
    Range("B1").Formula = "=SUM(A1:A3)"
    Rows(2).Insert
    Dim s
    s = Range("B1").Formula & " " & Range("A4").Value & " " & D(Range("A2").Value)
    Range("A1").EntireRow.Delete
    Check081 = s & " " & Range("B1").Formula & " " & Range("A3").Value
End Function

Function Check082()
    Range("A1").Value = 1
    Range("B1").Value = 2
    Range("C1").Formula = "=A1+B1"
    Columns("B").Delete
    Dim s
    s = Range("B1").Formula
    Columns(1).Insert
    Check082 = s & " " & Range("C1").Formula
End Function

Function Check083()
    Range("A1").Font.Bold = True
    Range("A1").Interior.Color = RGB(255, 0, 0)
    Range("A1").Font.Color = RGB(0, 0, 255)
    Check083 = Range("A1").Font.Bold & " " & Range("A2").Font.Bold & " " & Range("A1").Interior.Color & " " & Range("A2").Interior.Color & " " & Range("A1").Font.Color & " " & Range("A2").Font.Color
End Function

Function Check084()
    Check084 = Range("A1").Font.Size & " " & Range("A1").Font.Italic & " " & Range("A1").NumberFormat
End Function

Function Check085()
    Range("A1").Value = 1234.5678
    Range("A1").NumberFormat = "#,##0.00"
    Range("A2").Value = DateSerial(2024, 1, 31)
    Range("A2").NumberFormat = "yyyy-mm-dd"
    Range("A3").Value = 0.125
    Range("A3").NumberFormat = "0.0%"
    Check085 = Range("A1").Text & " " & Range("A2").Text & " " & Range("A3").Text & " " & TypeName(Range("A2").Value)
End Function

Function Check086()
    Range("A1:A4").Value = Application.Transpose(Array("cat", "dog", "Cat", "bird"))
    Check086 = Range("A1:A4").Find("dog").Address & " " & (Range("A1:A4").Find("zebra") Is Nothing) & " " & Range("A1:A4").Find("cat", LookAt:=xlWhole).Address & " " & Range("A1:A4").Find("i").Address & " " & Range("A1:A4").Find("Cat", MatchCase:=True).Address
End Function

Function Check087()
    Range("A1:B2").Value = 1
    Range("C3").Formula = "=A1"
    Check087 = Cells.SpecialCells(xlCellTypeLastCell).Address & " " & Cells.SpecialCells(xlCellTypeFormulas).Address & " " & Cells.SpecialCells(xlCellTypeConstants).Address
End Function

Function Check088()
    Range("A1:B1").Value = Array("Name", "Score")
    Range("A2:B2").Value = Array("cara", 7)
    Range("A3:B3").Value = Array("abe", 9)
    Range("A4:B4").Value = Array("bo", 1)
    Range("A1:B4").Sort Key1:=Range("B1"), Order1:=xlDescending, Header:=xlYes
    Check088 = Range("A1").Value & " " & Range("A2").Value & " " & Range("A3").Value & " " & Range("A4").Value
End Function

Function Check089()
    Range("A1").Value = "=SUM(1,2)"
    Range("B1:B2").Value = 4
    Range("C1:C2").Value = Range("B1:B2").Value
    Range("D1") = Range("C1")
    Check089 = Range("A1").Formula & " " & D(Range("A1").Value) & " " & Range("C2").Value & " " & Range("D1").Value
End Function

Function Check090()
    Dim r As Range
    Set r = Range("A1:A3")
    r.Value = 2
    Check090 = r.Cells.Count & " " & r(2).Address & " " & r.Count & " " & r.Row & " " & r.Column & " " & Range("B3:D5").Row & Range("B3:D5").Column
End Function

Function Check091()
    With ActiveSheet
        .Range("A1").Value = 3
        .Cells(2, 1).Value = 4
        Check091 = .Range("A1").Value + .Cells(2, 1).Value & " " & .Name
    End With
End Function

Function Check092()
    Check092 = Range(Cells(1, 1), Cells(2, 2)).Address & " " & Range("A1", "C3").Address & " " & Range(Range("B2"), "D4").Address & " " & Range("$A$1").Address & " " & Range("b2:a1").Address
End Function

Function Check093()
    On Error Resume Next
    Dim s, v
    v = Range("ZZZ1").Address
    s = Err.Number
    Err.Clear
    v = Range("A1048577").Address
    s = s & " " & Err.Number
    Err.Clear
    v = Cells(0, 1).Address
    s = s & " " & Err.Number
    Err.Clear
    Dim o As Object
    Set o = Range("A1")
    v = o.Nope
    Check093 = s & " " & Err.Number
End Function

Function Check094()
    Range("A1").Value = 5
    Range("A2").Formula = "=1/0"
    Check094 = IsEmpty(Range("A3")) & " " & IsError(Range("A2")) & " " & VarType(Range("A1")) & " " & VarType(Range("A3")) & " " & (Range("A1") * 2) & " " & IsNumeric(Range("A1"))
End Function

Function Check095()
    Range("A1").Value = 1E+20
    Range("A2").Value = 123456789
    Range("A3").Value = 1234567890123#
    Check095 = D(Range("A1").Value) & " " & Range("A2").Text & " " & D(Range("A3").Value)
End Function

Function Check096()
    Worksheets.Add After:=Worksheets(1)
    Worksheets("Sheet1").Range("A1").Value = 10
    Worksheets(2).Range("B2").Value = 20
    Check096 = D(Worksheets(2).Evaluate("B2*2")) & " " & D(Worksheets("Sheet1").Evaluate("A1+1")) & " " & ActiveSheet.Name & " " & Sheets("Sheet1").Range("A1").Value
End Function

Function Check097()
    Range("A1:A3").Value = 1
    Range("B1:B3").Value = 2
    Check097 = Application.WorksheetFunction.Sum(Range("A1:A3"), Range("B1:B3")) & " " & WorksheetFunction.CountBlank(Range("A1:C3")) & " " & WorksheetFunction.CountIfs(Range("A1:A3"), 1, Range("B1:B3"), 2)
End Function

Function Check098()
    Check098 = Workbooks.Count & " " & (ActiveWorkbook Is ThisWorkbook) & " " & ThisWorkbook.Sheets.Count & " " & ActiveWorkbook.Worksheets(1).Name
End Function

Function Check099()
    Range("A1:B1").NumberFormat = "0.00"
    Range("A2").NumberFormat = "@"
    Range("A2").Value = "123"
    Check099 = D(Range("A1:B1").NumberFormat) & " " & D(Range("A1:A2").NumberFormat) & " " & D(Range("A2").Value)
End Function

Function Check100()
    Range("A1").Value = "x"
    Range("A1").Value = Empty
    Range("B1").Value = "y"
    Range("B1").Value = ""
    Check100 = D(Range("A1").Value) & " " & D(Range("B1").Value) & " " & ActiveSheet.UsedRange.Address
End Function

Function Check101()
    Range("A1:C1").Value = Array(1, 2, 3)
    Range("A2:C2").Formula = "=A1*2"
    Check101 = D(Range("A2:C2").Formula) & " " & D(Range("A2:C2").FormulaR1C1)
End Function

Function Check102()
    Range("A1").Value = 3
    Range("A2").Value = 4
    Range("B1").Formula = "=A1*A2"
    Range("A1").Value = 10
    Check102 = Range("B1").Value & " " & Range("B1").Text
End Function

Function Check103()
    Dim i As Long
    For i = 1 To 20
        Cells(i, 1).Value = i
        Cells(i, 2).Formula = "=A" & i & "*2"
    Next
    Check103 = Cells(20, 2).Value & " " & Application.Sum(Range("B1:B20")) & " " & Cells(Rows.Count, 2).End(xlUp).Row
End Function

Function Check104()
    On Error Resume Next
    Range("A1:B1").Insert Shift:=xlDown
    Check104 = Err.Number & " " & Range("A1").Address
End Function

Function Check105()
    Range("A1").Value = 5
    Range("A1").Copy
    Range("C1").PasteSpecial Paste:=xlPasteValues
    Application.CutCopyMode = False
    Check105 = D(Range("C1").Value) & " " & D(Application.CutCopyMode)
End Function

Function Check106()
    Range("A1:C3").Value = 1
    Range("B2").ClearContents
    Check106 = Range("A1:C3").SpecialCells(xlCellTypeBlanks).Address & " " & Application.CountA(Range("A1:C3"))
End Function

Function Check107()
    Range("A2").Value = 1
    Check107 = Range("A1").End(xlDown).Address & " " & Range("A2").End(xlDown).Address & " " & Range("A2").End(xlUp).Address & " " & Range("A3").End(xlUp).Address
End Function

Function Check108()
    Range("A1").Value = "Hello"
    Range("A1").Font.Italic = True
    Range("A1").Font.Size = 14
    Check108 = Range("A1").Font.Italic & " " & Range("A1").Font.Size & " " & Range("A1").Font.Underline & " " & Range("A1").Interior.ColorIndex
End Function

Function Check109()
    Range("A1").Value = 42
    Range("A1").Cut Destination:=Range("B2")
    Check109 = D(Range("A1").Value) & " " & D(Range("B2").Value)
End Function

Function Check110()
    Range("A1").Value = 2
    Range("A2").Formula = "=A1^10"
    Range("A3").Formula = "=TEXT(A2,""#,##0"")"
    Range("A4").Formula = "=IF(A1>1,""big"",""small"")"
    Check110 = D(Range("A2").Value) & " " & D(Range("A3").Value) & " " & D(Range("A4").Value)
End Function

Function Check111()
    Range("A1").Formula = "=NA()"
    Range("A2").Formula = "=SQRT(-1)"
    Range("A3").Formula = "=NOPE()"
    Range("A4").Formula = "=""a""+1"
    Range("A5").Formula = "=A1:A2 A3:A4"
    Check111 = D(Range("A1").Value) & " " & D(Range("A2").Value) & " " & D(Range("A3").Value) & " " & D(Range("A4").Value) & " " & D(Range("A5").Value)
End Function

Function Check112()
    Range("A1").Formula = "=SEQUENCE(3)"
    Check112 = D(Range("A1:A3").Value) & " " & Range("A2").Formula & " " & Range("A2").HasFormula
End Function

Function Check113()
    Range("A1").Value = "=A1"
    Check113 = D(Range("A1").Value) & " " & Range("A1").Formula
End Function

Function Check114()
    Dim v
    v = Range("A1:B2").Value
    v(1, 2) = "set"
    Range("A1:B2").Value = v
    Check114 = D(Range("B1").Value) & " " & LBound(v, 1) & UBound(v, 2)
End Function

Function Check115()
    Range("A1").Value = 1.5
    Range("A2").Value = CLng(7)
    Range("A3").Value = CSng(0.5)
    Range("A4").Value = CByte(200)
    Check115 = D(Range("A1").Value) & " " & D(Range("A2").Value) & " " & D(Range("A3").Value) & " " & D(Range("A4").Value)
End Function

Function Check116()
    Dim ws
    Set ws = Worksheets.Add(After:=Worksheets(1), Count:=2)
    Check116 = ws.Name & " " & Worksheets.Count & " " & Worksheets(2).Name & " " & Worksheets(3).Name & " " & ActiveSheet.Name
End Function

Function Check117()
    Check117 = ActiveSheet.Next Is Nothing
    Worksheets.Add After:=Worksheets(1)
    Check117 = Check117 & " " & Worksheets(1).Next.Name & " " & Worksheets(2).Previous.Name
End Function

Function Check118()
    Worksheets.Add After:=Worksheets(1)
    Worksheets(2).Move Before:=Worksheets(1)
    Check118 = Worksheets(1).Name & " " & Worksheets(2).Name & " " & ActiveSheet.Name
End Function

Function Check119()
    Range("A1:A5").Value = Application.Transpose(Array(5, 3, 8, 1, 4))
    Range("A1:A5").Sort Key1:=Range("A1"), Order1:=xlAscending, Header:=xlNo
    Check119 = D(WorksheetFunction.Transpose(Range("A1:A5")))
End Function

Function Check120()
    Range("A1").Value = "x"
    Range("A1").Value = Null
    Check120 = D(Range("A1").Value)
End Function
