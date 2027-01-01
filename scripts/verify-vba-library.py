"""Regenerate tests/vba_library.tsv from desktop Excel.

Each case is a VBA expression, optionally preceded by statements joined
with " ;; " (for example arrays for NPV or IRR). Excel evaluates every case
in its own Function and reports TypeName(v) & ":" & CStr(v), "Null:Null",
or "Error n" when the expression raises run-time error n. The native test
in src/vba_library_tests.blood evaluates the same cases in the interpreter.

Usage: python3 scripts/verify-vba-library.py [--host user@host] [--list]
The host defaults to EXCEL_SSH_HOST or `git config sheets.excelHost`.
"""
import argparse
import base64
import os
from pathlib import Path
import queue
import subprocess
import sys
import threading

root = Path(__file__).resolve().parents[1]
fixture = root/'tests/vba_library.tsv'


def q(s):
    return '"' + s.replace('"', '""') + '"'


def cases():
    out = []
    add = out.append
    # Format with named numeric formats.
    values = ['0', '1', '-1', '1234.5678', '-1234.5678', '0.5', '0.005', '1E+20', '0.0000001', '123456789',
              '2.5', '-0.4', 'CCur(1234.5)', 'CSng(3.14159)', 'True', '"12.5"', 'Empty', 'Null', '#1/2/2027#']
    for fmt in ['General Number', 'Currency', 'Fixed', 'Standard', 'Percent', 'Scientific', 'Yes/No', 'True/False', 'On/Off']:
        for v in values:
            add(f'Format({v}, {q(fmt)})')
    dates = ['#1/2/2027 3:04:05 PM#', '#12/31/1999#', '#12:00:01 AM#', '0.75', '45000.25', '"1/2/2027"', '-1.5']
    for fmt in ['General Date', 'Long Date', 'Medium Date', 'Short Date', 'Long Time', 'Medium Time', 'Short Time']:
        for d in dates:
            add(f'Format({d}, {q(fmt)})')
    for v in values + ['#1/2/2027 3:04:05 PM#', '#3:04:05 PM#', '"abc"', '""', '1/3', 'CDbl(1E+15)', '1E+15', '-1E-20', 'CLng(-7)']:
        add(f'Format({v})')
    masks = ['0', '0.00', '#,##0', '#,##0.00', '#.##', '0%', '0.0%', '0.00E+00', '0.0E-0', '##0.0E+0', '0.00e+00',
             '$#,##0.00;($#,##0.00)', '0;-0;"zero"', '0.00;;', ';;', '000-00-0000', '"Total: "0', '#', '#,##0,',
             '#,##0,,"M"', '0.0#', '#.', '0.###', '.00', '00000', '\\$0.00', '0 "units"', '#,#', '0.0;(0.0);"-"',
             '+0;-0', '0.00;-0.00;', '#,##0.00 ;(#,##0.00)', '0,000.00', '# ?/?', '0.0\\%', '%0', '"x";"y";"z"']
    for m in masks:
        for v in ['0', '1234.5678', '-1234.5678', '0.5', '7', '-0.001']:
            add(f'Format({v}, {q(m)})')
    when = ['#1/2/2027 3:04:05 PM#', '#7/14/1999 11:09:00 AM#']
    dmasks = ['d', 'dd', 'ddd', 'dddd', 'ddddd', 'dddddd', 'w', 'ww', 'm', 'mm', 'mmm', 'mmmm', 'q', 'y', 'yy', 'yyyy',
              'h', 'hh', 'n', 'nn', 's', 'ss', 'ttttt', 'AM/PM', 'am/pm', 'A/P', 'a/p', 'AMPM', 'c', 'h:m', 'hh:mm:ss',
              'm/d/yy', 'mmmm d, yyyy', 'dddd, mmmm dd, yyyy', 'yyyy-mm-dd hh:nn:ss', 'h:mm AM/PM', 'hh\\h nn\\m',
              'h:mm:ss a/p', 'hh:mm', 'mm:ss', 'h m', 'd-mmm-yy', 'yy/mm/dd', 'dd.mm.yyyy', '"Q"q yyyy', 'mmm yyyy',
              'h "o\'clock"', 'dddd d', 'hh:nn AMPM', 'yyyymmdd', 'c AM/PM', 'y yy', '[h]:mm', 'd/m', 'ww "w"']
    for m in dmasks:
        for d in when:
            add(f'Format({d}, {q(m)})')
    for d in ['#1/1/2027#', '#12/31/2026#', '#1/3/2027#', '#12/29/2025#', '#1/1/2021#', '#12/29/2003#']:
        for fdw in [1, 2, 7]:
            add(f'Format({d}, "w", {fdw})')
            for fwy in [1, 2, 3]:
                add(f'Format({d}, "ww", {fdw}, {fwy})')
    for s, m in [('abc', '@@@@@'), ('abc', '!@@@@@'), ('abcdef', '@@@'), ('abcdef', '!@@@'), ('5551234567', '(@@@) @@@-@@@@'),
                 ('abc', '&&&&&'), ('abc', '!&&&&&'), ('Hello', '<'), ('Hello', '>'), ('Hello', '>@@@@@@@'), ('ab', '@-@-@'),
                 ('ab', '&-&-&'), ('', '@@'), ('', '&&'), ('abc', '@@;"empty"'), ('', '@@;"empty"'), ('xyz', '"<"@">"'),
                 ('abcd', '@ @'), ('abc', '\\@@'), ('12', '@@@@'), ('abc', 'x'), ('MiXeD', '<@@@@@@')]:
        add(f'Format({q(s)}, {q(m)})')
    for expr in ['Format(Null, "0")', 'Format(Empty, "0.00")', 'Format("", "0")', 'Format("12.5", "0.0")', 'Format("abc", "0.0")',
                 'Format(True, "0")', 'Format(False, "0.00")', 'Format(-0.4, "0")', 'Format(0.5, "0")', 'Format(1.5, "0")',
                 'Format(2.5, "0")', 'Format(1.005, "0.00")', 'Format(0.125, "0.00")', 'Format(-2.5, "0")', 'Format(1E+300, "0.00E+00")',
                 'Format(123.456, "")', 'Format(5, "General Number")', 'Format(0.1 + 0.2, "0.000000000000000000")',
                 'Format(CCur(12.34), "0.000")', 'Format(Now, "")=Format(Now)', 'Format(#1/2/2027#, "0.00")', 'Format(45000.5, "dd/mm/yyyy hh:nn")',
                 'Format(1234567.891, "#,##0.000")', 'Format(-1234567.891, "#,##0.000;[Red]#,##0.000")', 'Format(0.00001, "0.00%")',
                 'Format(12, "0.00E+00;(0.00E+00)")', 'Format(-12, "0.00E+00;(0.00E+00)")', 'Format(99.999, "0.00")',
                 'Format(999999.999, "#,##0.00")', 'Format(-0.001, "0.00;(0.00);\\z")', 'Format(0, "0.00;(0.00);\\z")',
                 'Format(1, "mm/dd")', 'Format(36525, "yyyy")', 'Format("3/4/2027", "yyyy-mm-dd")', 'Format("hello", "yyyy")',
                 'Format(12345.678, "Currency")', 'Format(-12345.678, "Currency")', 'Format(0.1234, "Percent")',
                 'Format(1.5, "Yes/No")', 'Format(-2147483648#, "#,##0")', 'Format(CLng(255), "00000000")', 'Format(1E+16, "0")',
                 'Format(123456789012345#, "0")', 'Format(2 ^ 53, "#,##0")']:
        add(expr)
    for args in ['1234.5678', '1234.5678, 0', '1234.5678, 3', '0.5, , vbFalse', '0.5, , vbTrue', '-1234.5, 2, , vbTrue',
                 '-1234.5, 2, , vbFalse', '1234567, 2, , , vbFalse', '1234567, 2, , , vbTrue', '0', '-0.004, 2', '12.345, -1',
                 '"12.5", 1', 'True', '1E+20, 2']:
        add(f'FormatNumber({args})')
        add(f'FormatCurrency({args})')
        add(f'FormatPercent({args})')
    for expr in ['FormatNumber(Null)', 'FormatCurrency("abc")', 'FormatPercent(0.12345, 1)', 'FormatCurrency(-5, 0, , vbFalse)',
                 'FormatNumber(1, 2, vbUseDefault, vbUseDefault, vbUseDefault)', 'FormatNumber(1234.5, 2, vbTrue, vbTrue, vbTrue)']:
        add(expr)
    for d in ['#1/2/2027 3:04:05 PM#', '#1/2/2027#', '#3:04:05 PM#', '0', '"1/2/2027 13:45"']:
        for k in range(5):
            add(f'FormatDateTime({d}, {k})')
    add('FormatDateTime(#1/2/2027#)')
    add('FormatDateTime(Null)')
    add('FormatDateTime("abc")')
    add('FormatDateTime(#1/2/2027#, 5)')
    # DateAdd
    for interval, n, d in [('yyyy', 1, '#2/29/2024#'), ('yyyy', -1, '#1/2/2027#'), ('q', 1, '#11/30/2026#'), ('q', -2, '#5/31/2027#'),
                           ('m', 1, '#1/31/2027#'), ('m', 1, '#1/31/2024#'), ('m', -13, '#3/31/2027#'), ('m', 0, '#1/31/2027#'),
                           ('y', 10, '#1/2/2027#'), ('d', 10, '#1/2/2027#'), ('d', -400, '#1/2/2027#'), ('w', 3, '#1/2/2027#'),
                           ('ww', 2, '#1/2/2027#'), ('h', 5, '#1/2/2027 10:00:00 PM#'), ('n', 90, '#1/2/2027#'),
                           ('s', 3661, '#1/2/2027#'), ('s', -1, '#1/2/2027#'), ('h', -1, '#12:30:00 AM#'), ('d', 1.7, '#1/2/2027#'),
                           ('d', -1.7, '#1/2/2027#'), ('m', 1.5, '#1/31/2027#'), ('h', 1.5, '#1/2/2027#'), ('yyyy', 8000, '#1/2/2027#'),
                           ('d', 1, '"1/2/2027"'), ('D', 1, '#1/2/2027#'), ('x', 1, '#1/2/2027#'), ('d', 1, '45000'), ('n', 1, '-1.5'),
                           ('s', 30, '#1/2/2027 11:59:59 PM#'), ('yyyy', 1, '#2/28/2027 6:00:00 PM#'), ('m', 1, '0')]:
        add(f'DateAdd({q(interval)}, {n}, {d})')
    add('DateAdd("d", 1, Null)')
    add('DateAdd("d", Null, #1/2/2027#)')
    add('DateAdd("d", "2", #1/2/2027#)')
    add('DateAdd("d", 1, "abc")')
    # DateDiff
    pairs = [('#1/2/2027#', '#3/15/2028#'), ('#3/15/2028#', '#1/2/2027#'), ('#12/31/2026 11:59:59 PM#', '#1/1/2027#'),
             ('#1/1/2027#', '#1/1/2027#'), ('#1/3/2027#', '#1/10/2027#'), ('#1/2/2027 10:30:00 AM#', '#1/2/2027 2:15:30 PM#'),
             ('#12/29/2025#', '#1/5/2026#'), ('#2/28/2027 11:00:00 PM#', '#3/1/2027 1:00:00 AM#')]
    for interval in ['yyyy', 'q', 'm', 'y', 'd', 'w', 'ww', 'h', 'n', 's']:
        for a, b in pairs:
            add(f'DateDiff({q(interval)}, {a}, {b})')
    for fdw in [1, 2, 4, 7]:
        add(f'DateDiff("ww", #1/2/2027#, #2/1/2027#, {fdw})')
        add(f'DateDiff("ww", #1/4/2027#, #1/11/2027#, {fdw})')
        add(f'DateDiff("w", #1/2/2027#, #2/1/2027#, {fdw})')
    add('DateDiff("d", Null, #1/2/2027#)')
    add('DateDiff("d", "1/1/2027", "1/2/2027")')
    add('DateDiff("z", #1/1/2027#, #1/2/2027#)')
    add('DateDiff("d", #1/1/2027 11:00:00 PM#, #1/2/2027 1:00:00 AM#)')
    add('DateDiff("h", -1.5, 0.25)')
    add('DateDiff("d", -1.5, 0.25)')
    add('DateDiff("s", #1/1/1900#, #1/1/2027#)')
    # DatePart
    for interval in ['yyyy', 'q', 'm', 'y', 'd', 'w', 'ww', 'h', 'n', 's']:
        for d in ['#1/2/2027 3:04:05 PM#', '#12/31/2024 11:59:59 PM#']:
            add(f'DatePart({q(interval)}, {d})')
    for d in ['#1/1/2027#', '#12/31/2026#', '#1/4/2027#', '#12/29/2003#', '#12/31/2007#', '#12/30/2019#', '#1/1/2021#', '#12/31/2012#']:
        for fdw in [1, 2, 5]:
            for fwy in [1, 2, 3]:
                add(f'DatePart("ww", {d}, {fdw}, {fwy})')
        add(f'DatePart("w", {d}, 2)')
    add('DatePart("d", Null)')
    add('DatePart("m", "3/4/2027")')
    add('DatePart("x", #1/1/2027#)')
    add('DatePart("ww", #1/1/2027#, 8)')
    add('DatePart("ww", #1/1/2027#, 1, 4)')
    add('DatePart("w", #1/1/2027#, 0)')
    # DateValue and TimeValue
    for s in ['1/2/2027', 'January 2, 2027', '2 Jan 2027', '2027-01-02', '1/2/2027 3:04 PM', 'Feb 30, 2027', 'abc', '3:04:05 PM', '13:45']:
        add(f'DateValue({q(s)})')
    for s in ['3:04:05 PM', '13:45', '1/2/2027 6:30 AM', '12:00 AM', '25:00', 'abc', '6 PM']:
        add(f'TimeValue({q(s)})')
    add('DateValue(#1/2/2027 3:04:05 PM#)')
    add('TimeValue(#1/2/2027 3:04:05 PM#)')
    add('DateValue(Null)')
    add('TimeValue(45000.75)')
    add('DateValue(45000.75)')
    for m in [1, 2, 9, 12]:
        add(f'MonthName({m})')
        add(f'MonthName({m}, True)')
    add('MonthName(0)')
    add('MonthName(13)')
    add('MonthName("3")')
    add('MonthName(Null)')
    for w in [1, 2, 7]:
        add(f'WeekdayName({w})')
        add(f'WeekdayName({w}, True)')
        add(f'WeekdayName({w}, False, vbMonday)')
    add('WeekdayName(0)')
    add('WeekdayName(8)')
    add('WeekdayName(1, , 0)')
    add('WeekdayName(1, , 8)')
    for s in ['"2/30/2027"', '"13/1/2027"', '"1/13/2027"', '"Jan 5"', '45000', '"12:30"', '""', 'Null', '"2027-02-29"', '"2028-02-29"',
              '#1/2/2027#', '"1/2"', '"31 December 1899"', '"abc"', '"1.5"', 'True', 'Empty', '"12/31/9999"', '"1/1/100"', '"1/1/99"']:
        add(f'IsDate({s})')
    for expr in ['Weekday(#1/2/2027#)', 'Weekday(#1/2/2027#, vbMonday)', 'Weekday(#1/2/2027#, 0)', 'Weekday(#1/2/2027#, 8)']:
        add(expr)
    # Strings
    for s in ['hello WORLD', "o'neil mc-donald", 'ABC def-GHI', '  two  spaces', 'x.y,z', '123abc', 'ÉCOLE élève', 'a\tb']:
        s = s.replace('\t', '" & vbTab & "')
        for c in [1, 2, 3]:
            add(f'StrConv("{s}", {c})')
    for expr in ['Len(StrConv("abc", vbUnicode))', 'AscW(Mid(StrConv("abc", vbUnicode), 2, 1))', 'LenB(StrConv("abc", vbFromUnicode))',
                 'StrConv(StrConv("hello", vbFromUnicode), vbUnicode)', 'AscB(StrConv("AB", vbFromUnicode))', 'StrConv(Null, 1)',
                 'StrConv("abc", 0)', 'StrConv("abc", 99)', 'StrConv("abc", vbUpperCase + vbProperCase)', 'StrConv("abc", vbWide)',
                 'LenB("abc")', 'LenB("")', 'LenB(Null)', 'LenB("é")', 'LenB(LeftB("abc", 2))', 'LeftB("abc", 2)', 'LenB(LeftB("abc", 3))',
                 'AscW(LeftB("abc", 3) & ChrB(0))', 'RightB("abc", 4)', 'LenB(RightB("abc", 3))', 'MidB("abcd", 3, 4)', 'MidB("abcd", 3)',
                 'LenB(MidB("abcd", 2, 3))', 'MidB("abcd", 0, 1)', 'InStrB("abcabc", "c")', 'InStrB(4, "abcabc", "c")', 'InStrB("abc", "")',
                 'InStrB("abc", "z")', 'InStrB(1, "ABC", "b", vbTextCompare)', 'InStrB("abc", ChrB(99))', 'AscB("A")', 'AscB("é")', 'AscB("")',
                 'AscB(ChrW(8364))', 'LenB(ChrB(65))', 'AscW(ChrB(65) & ChrB(66))', 'ChrB(256)', 'ChrB(-1)', 'AscW(ChrB(200) & ChrB(1))',
                 'Space(3) & "x"', 'Space$(0)', 'Space(-1)', 'String(3, "ab")', 'String(3, 65)', 'String$(2, 321)', 'String(0, "x")',
                 'String(2, "")', 'String(-1, "x")', 'UCase$("abc")', 'LCase$("ABC")', 'Left$("abc", 1)', 'Mid$("abc", 2)', 'Trim$("  a  ")',
                 'Hex$(255)', 'Hex(-1)', 'Hex(CByte(255))', 'Oct$(8)', 'Oct(-1)', 'Hex(2147483647)', 'Hex(65536)', 'Hex(Null)',
                 'Hex(1.5)', 'Hex(2.5)', 'Oct(CInt(-8))', 'Hex$("15")', 'Chr$(65)', 'ChrW$(8364)', 'AscW(ChrW$(8364))', 'Str$(-5)',
                 'Format$(5, "00")', 'Error$(11)', 'LTrim$("  x")', 'StrReverse("abc")',
                 'Left(Null, 1)', 'Right$("abc", 2)', 'Asc("€")', 'Chr(128)', 'LCase(Null)']:
        add(expr)
    # Finance
    for expr in ['Pmt(0.05 / 12, 360, 200000)', 'Pmt(0.05 / 12, 360, 200000, 0, 1)', 'Pmt(0, 12, 1200)', 'Pmt(0.1, 10, -1000, 500)',
                 'Pmt(0.08, 5, 0, 10000)', 'Pmt(0.05, 0, 100)', 'Pmt(-0.5, 10, 100)', 'Pmt(0.05, 10, 100, 0, 2)', 'Pmt("0.05", 10, 100)',
                 'IPmt(0.1 / 12, 1, 36, 8000)', 'IPmt(0.1, 3, 3, 8000)', 'IPmt(0.1, 1, 3, 8000, 0, 1)', 'IPmt(0.1, 2, 3, 8000, 0, 1)',
                 'IPmt(0.1, 0, 3, 8000)', 'IPmt(0.1, 4, 3, 8000)', 'IPmt(0, 1, 3, 300)', 'IPmt(0.1, 2.5, 3, 8000)',
                 'PPmt(0.1 / 12, 1, 24, 2000)', 'PPmt(0.08, 10, 10, 200000)', 'PPmt(0.1, 1, 3, 8000, 0, 1)', 'PPmt(0.1, 5, 3, 8000)',
                 'PPmt(0, 2, 4, 400)', 'FV(0.06 / 12, 10, -200, -500, 1)', 'FV(0.12 / 12, 12, -1000)', 'FV(0.11 / 12, 35, -2000, , 1)',
                 'FV(0, 10, -100, -1000)', 'FV(-1, 10, 100)', 'FV(0.05, 0, -100, -1000)', 'PV(0.08 / 12, 240, 500)', 'PV(0.1, 5, 0, 1000)',
                 'PV(0, 5, 100, 50)', 'PV(0.1, 5, 100, 0, 1)', 'NPer(0.12 / 12, -100, -1000, 10000, 1)', 'NPer(0.01, -100, 1000)',
                 'NPer(0, -100, 1000)', 'NPer(0.01, 0, 1000)', 'NPer(0.01, -100, 1000, 0, 1)', 'NPer(0.1, 100, 1000)', 'NPer(0, 0, 1000)',
                 'Rate(48, -200, 8000)', 'Rate(48, -200, 8000) * 12', 'Rate(10, 0, -1000, 2000)', 'Rate(10, -100, 1000, 0, 1)',
                 'Rate(10, -100, 1000, 0, 0, 0.5)', 'Rate(5, 100, 1000)', 'Rate(0, -100, 1000)', 'Rate(360, -1073.64, 200000)',
                 'Rate(12, -100, 1200)', 'DDB(2400, 300, 10, 1)', 'DDB(2400, 300, 10, 2)', 'DDB(2400, 300, 10, 10)',
                 'DDB(2400, 300, 10 * 12, 1)', 'DDB(2400, 300, 10, 2, 1.5)', 'DDB(2400, 300, 10, 11)', 'DDB(2400, 300, 10, 0)',
                 'DDB(2400, 300, 10, 1.5)', 'DDB(1000, 100, 5, 5)', 'DDB(100, 200, 5, 1)', 'DDB(2400, 300, 0, 1)', 'SLN(30000, 7500, 10)',
                 'SLN(30000, 7500, 0)', 'SLN(30000, 7500, -2)', 'SYD(30000, 7500, 10, 1)', 'SYD(30000, 7500, 10, 10)', 'SYD(30000, 7500, 10, 11)',
                 'SYD(30000, 7500, 10, 0)', 'SYD(30000, 7500, 10, 2.5)', 'SYD(30000, 7500, 0, 1)', 'Pmt(Null, 10, 100)', 'SLN(1, 0, "2")']:
        add(expr)
    arr = 'Dim a(4) As Double ;; a(0) = -70000: a(1) = 12000: a(2) = 15000: a(3) = 18000: a(4) = 21000 ;; '
    for expr in ['IRR(a)', 'IRR(a, 0.1)', 'NPV(0.1, a)', 'MIRR(a, 0.1, 0.12)', 'NPV(0, a)', 'NPV(-1, a)', 'IRR(a, -1)']:
        add(arr + expr)
    add('Dim a(2) As Double ;; a(0) = 100: a(1) = 200: a(2) = 300 ;; IRR(a)')
    add('Dim a(2) As Double ;; a(0) = 100: a(1) = 200: a(2) = 300 ;; MIRR(a, 0.1, 0.1)')
    add('Dim a(2) As Double ;; a(0) = -100: a(1) = 200: a(2) = -300 ;; IRR(a)')
    add('Dim a(0) As Double ;; a(0) = -100 ;; IRR(a)')
    add('Dim a(1) As Double ;; a(0) = -100: a(1) = 110 ;; IRR(a)')
    add('Dim a(1) As Double ;; a(0) = -100: a(1) = 110 ;; NPV(0.1, a)')
    add('Dim a(3) As Double ;; a(0) = -1000: a(1) = 500: a(2) = 400: a(3) = 300 ;; MIRR(a, 0.08, 0.1)')
    add('Dim a(1 To 3) As Double ;; a(1) = -100: a(2) = 60: a(3) = 60 ;; IRR(a)')
    # Excel refuses to compile Len(12), NPV(0.1, 5), and Variant or Long
    # arrays passed to IRR or NPV, so those are not cases.
    # Information and conversion
    for expr in ['IsError(CVErr(2007))', 'IsError(5)', 'IsError("Error 5")', 'TypeName(CVErr(5))', 'VarType(CVErr(5))', 'CVErr(2042)',
                 'CStr(CVErr(7))', 'Error(5)', 'Error$(11)', 'Error(0)', 'Error(1004)', 'Error(32000)', 'Error(-1)', 'Error(65536)', 'Error(9)',
                 'Error(94)', 'Error(76)', 'Error(457)', 'Error(999)', 'Error(3)', 'Error(71)', 'Error(62)',
                 'QBColor(0)', 'QBColor(1)', 'QBColor(7)', 'QBColor(8)', 'QBColor(12)', 'QBColor(15)', 'QBColor(16)', 'QBColor(-1)', 'QBColor(2.6)',
                 'RGB(255, 128, 0)', 'RGB(300, 0, 0)', 'RGB(0, 0, 255)', 'RGB(-1, 0, 0)', 'RGB(1.5, 2.5, 3.5)', 'RGB(0, 256, 0)',
                 'Partition(20, 0, 98, 5)', 'Partition(-5, 0, 98, 5)', 'Partition(99, 0, 98, 5)', 'Partition(0, 0, 98, 5)', 'Partition(98, 0, 98, 5)',
                 'Partition(1, 0, 9, 1)', 'Partition(15, 10, 20, 100)', 'Partition(5, 10, 0, 1)', 'Partition(5, 0, 10, 0)', 'Partition(5, -1, 10, 1)',
                 'Partition(1000, 0, 9999, 100)', 'Partition(Null, 0, 10, 1)', 'Partition(25.7, 0, 100, 10)', 'Partition(3, 1, 1, 1)',
                 'TypeName(1)', 'TypeName(70000)', 'TypeName(1.5)', 'TypeName(1!)', 'TypeName(1@)', 'TypeName(CByte(1))', 'TypeName(True)',
                 'TypeName(#1/1/2027#)', 'TypeName("")', 'TypeName(Empty)', 'TypeName(Null)', 'TypeName(Nothing)', 'TypeName(1^)', 'TypeName(Array(1))',
                 'TypeName(CDec(1))', 'VarType(CDec(1))', 'CDec("1.5") * 2', 'TypeName(CDec(1) + 1)', 'CDec(1) / 3',
                 'VarType(1)', 'VarType(70000)', 'VarType(1.5)', 'VarType(1!)', 'VarType(1@)', 'VarType(CByte(1))', 'VarType(True)',
                 'VarType(#1/1/2027#)', 'VarType("")', 'VarType(Empty)', 'VarType(Null)', 'VarType(Nothing)', 'VarType(1^)', 'VarType(Array(1))',
                 'TypeName(Split("a"))', 'VarType(Split("a"))', 'Dim x() As Long ;; TypeName(x)', 'Dim x() As Long ;; VarType(x)',
                 'Dim x As Object ;; TypeName(x)', 'Dim c As New Collection ;; TypeName(c)', 'Dim x As Variant ;; VarType(x)',
                 'IsNumeric(CVErr(5))', 'IsDate(CVErr(5))', 'IsEmpty(CVErr(5))', 'CLng(CVErr(5))', 'CVErr(5) = 5', 'CVErr("x")',
                 'IsError(CVErr(0))', 'CVErr(65536)', 'CVErr(-1)', 'IsMissing(5)', 'IsNull(Null + 1)', 'CInt("12")']:
        add(expr)
    # Quirks found while probing Excel.
    for expr in ['Format(0.00001)', 'Format(1.23456789E-07)', 'Format(1.5E-08)', 'Format(1E-10)', 'Format(1.23E-15)',
                 'Format(1E-15)', 'Format(CSng(1E-07))', 'Format(CSng(1.5E-09))', 'Format(1234567890123456#)',
                 'Format(0.5, "0%0")', 'Format(0.5, "#%")', 'Format(0.5, "%#")', 'Format(0.5, "0.0%%")', 'Format(0.5, "%0.0")',
                 'Format(12, "0 %")', 'Format(12, "$0%")', 'Format(12, "[Red]0")', 'Format(12, "0[x]0")',
                 'Format(#1/2/2027 3:04:05 PM#, "h[m]")', 'Format(5, "x")', 'Format(5, "Hello")', 'Format(5, "0 Hello")',
                 'Format(#1/2/2027#, "abc")', 'Format(5, "ab@")', 'Format(5, "@@@")', 'Format(-5, "@@@")', 'Format(1234.5, "@")',
                 'Format(#1/2/2027#, "@@")', 'Format(True, "@@@@@@")', 'Format(5, "<")', 'Format("abc", "!")', 'Format(12.5, "!0.0")',
                 'Format(12.5, "!")', 'Format("abc", "!<")', 'Format("ABC", "<&")', 'Format("abc", "0.00;@")', 'Format("", "0.00;@")',
                 'Format(0, "@;x")', 'Format(Null, "0;0;0;""nil""")', 'Format(Null, "@;""nil""")', 'Format(Empty, "0;0;""zero""")',
                 'Format(Empty, "0;0;0;""nil""")', 'Format("", "0;0;""zero"";""nil""")', 'Format(Null, "dd;;;""nil""")',
                 'Format(-5, "0;0;0;x")', 'Format(Empty, "@;""e""")', 'Format("", "@;""e""")', 'Format(Empty, "dd")', 'Format(0, "dd")',
                 'Format(Null, "@")', 'Format(-1.5, "c")', 'Format(0, "c")', 'Format(0.5, "c")', 'Format(1, "c")', 'Format(0, "General Date")',
                 'Format(#1/2/2027#, "ttttt")', 'Format(0.25, "ddddd")', 'Format(0.125, "0.00")', 'Format(2.675, "0.00")',
                 'Format(1234567890123456789#, "0")', 'Format(1 / 3, "0.00000000000000000000")', 'Format(CSng(0.1), "0.0000000000")',
                 'Format(CCur(0.00005), "0.0000")', 'Format(0.001, "0;-0;""zero""")', 'Format(0.001, "0.0;(0.0)")', 'Format(-5, "x")',
                 'Format(-5, """neg""")', 'Format("abc", "@@@;")', 'Format(1234.5, "mm:ss")', 'Format(0.04, "0%;(0%);""none""")',
                 'Format(-0.004, "0%;(0%);""none""")', 'Format(1234567, "#,##0,")', 'Format(1234567, "0.0,,")', 'Format(1E+100, "#,##0")',
                 'FormatDateTime(0, 2)', 'FormatDateTime(0.5, 1)', 'FormatCurrency(Null)', 'FormatPercent(Null)',
                 'DateAdd("d", 1.5, #1/2/2027#)', 'DateAdd("d", 2.5, #1/2/2027#)', 'DateAdd("d", -0.5, #1/2/2027#)',
                 'DateAdd("h", 0.9, #1/2/2027#)', 'DateAdd("m", 2.5, #1/31/2027#)', 'DateAdd("m", -1.5, #1/31/2027#)',
                 'DateAdd("d", 3000000, #1/2/2027#)', 'DateAdd("d", 1, #12/31/9999#)', 'DateAdd("yyyy", -2000, #1/2/2027#)',
                 'DateAdd("d", -1, #1/1/100#)', 'DatePart("ww", #1/1/2027#, 1, 0)', 'DatePart("ww", #12/31/2026#, 2, 3)',
                 'DatePart("ww", #12/31/2026#, 7, 1)', 'DateValue(45000)', 'DateValue(CDate(45000.5))', 'TimeValue(CDate(45000.5))',
                 'DateValue(True)', 'TimeValue("")', 'TimeValue(Null)', 'DateDiff("s", #1/1/2027#, #1/2/2027#)',
                 'DDB(100, 200, 5, 2)', 'DDB(1000, 900, 5, 1)', 'DDB(1000, 900, 5, 2)', 'DDB(2400, 300, 10, 9.5)',
                 'Dim a(2) As Double ;; a(0) = -100: a(1) = -200: a(2) = -300 ;; MIRR(a, 0.1, 0.1)',
                 'StrConv("hello" & vbCrLf & "world", 3)', 'StrConv("a1b c_d", vbProperCase)', 'StrConv("ÀÉÎ õü", 2)',
                 'InStrB(2, "abc", "b")', 'InStrB(3, "abc", "b")', 'LenB(StrConv("héllo", vbFromUnicode))',
                 'AscB(MidB(StrConv("hé", vbFromUnicode), 2, 1))', 'StrConv(ChrB(104) & ChrB(105), vbUnicode)',
                 'Partition(-1, 0, 10, 5)', 'Partition(11, 0, 10, 5)', 'Partition(50, 0, 100, 25)', 'Partition(7, 5, 9, 2)',
                 'DateDiff("ww", #1/1/2027#, #12/31/2027#, vbMonday)', 'DateDiff("ww", #12/31/2027#, #1/1/2027#, vbMonday)',
                 'DateDiff("w", #12/31/2027#, #1/1/2027#)', 'DateDiff("yyyy", #12/31/2026#, #1/1/2027#)',
                 'DateDiff("q", #3/31/2027#, #4/1/2027#)', 'DateDiff("m", #1/31/2027#, #2/1/2027#)', 'DateDiff("n", -0.25, 0.25)',
                 'DatePart("y", #12/31/2028#)', 'DatePart("q", #10/1/2027#)', 'DatePart("w", #1/2/2027#, vbSaturday)',
                 'IsDate("Jan 32, 2027")', 'IsDate("2/29/2028")', 'IsDate("1/2/2027 25:00")', 'IsDate("noon")',
                 'MonthName(12, False)', 'WeekdayName(7, True, vbSaturday)', 'WeekdayName(3, False, vbUseSystemDayOfWeek)']:
        add(expr)
    # Week numbers around the new year, where Format and DatePart differ.
    for y in list(range(2000, 2013)) + [1995, 2019, 2023]:
        for d in (29, 30, 31):
            for f in (1, 2, 3, 7):
                add(f'Format(#12/{d}/{y}#, "ww", {f}, 2) & "/" & DatePart("ww", #12/{d}/{y}#, {f}, 2)')
    seen = set()
    unique = []
    for c in out:
        if c not in seen:
            seen.add(c)
            unique.append(c)
    return unique


def escape(s):
    return s.replace('\\', '\\\\').replace('\t', '\\t').replace('\r', '\\r').replace('\n', '\\n').replace('\0', '\\0')


def body(expr):
    parts = expr.split(' ;; ')
    return parts[:-1], parts[-1]


def module(chunk):
    lines = ['Private Function D(v) As String',
             'If IsArray(v) Then D = "Array": Exit Function',
             'If IsObject(v) Then D = "Object": Exit Function',
             'If IsNull(v) Then D = "Null:Null": Exit Function',
             'D = TypeName(v) & ":" & CStr(v)',
             'End Function']
    for i, expr in chunk:
        stmts, value = body(expr)
        lines += [f'Public Function C{i}() As String', 'On Error GoTo E']
        lines += stmts
        lines += [f'C{i} = D({value})', 'Exit Function', f'E: C{i} = "Error " & Err.Number', 'End Function']
    return '\r\n'.join(lines) + '\r\n'


def session(host, groups):
    """Evaluate groups of cases in one Excel. Yields (kind, value) events."""
    script = ['& {', '$excel = New-Object -ComObject Excel.Application', 'try {',
              '$excel.Visible = $false', '$excel.DisplayAlerts = $false', '$excel.AutomationSecurity = 1',
              'Add-Type -Namespace Lab -Name Win -MemberDefinition \'[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);\'',
              '$xlpid = 0; [void][Lab.Win]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$xlpid); Write-Output "PID`t$xlpid"',
              'Write-Output "VERSION`t$($excel.Version) build $($excel.Build)"', '$book = $excel.Workbooks.Add()']
    for n, chunk in enumerate(groups):
        code = base64.b64encode(module(chunk).encode('utf-8')).decode()
        script.append(f'Write-Output "START`t{n}"')
        script.append(f'$m = $book.VBProject.VBComponents.Add(1); $m.Name = "Cases{n}"')
        script.append(f'$m.CodeModule.AddFromString([Text.Encoding]::UTF8.GetString([Convert]::FromBase64String("{code}")))')
        ids = ','.join(str(i) for i, _ in chunk)
        script.append(f'foreach ($i in @({ids})) {{')
        script.append(f'  try {{ $r = [string]$excel.Run("Cases{n}.C$i") }} catch {{ $r = "COMPILE " + $_.Exception.Message }}')
        script.append('  Write-Output ("$i`t" + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($r)))')
        script.append('}')
    script += ['$book.Close($false)',
               '} finally { $m = $null; $book = $null; $excel.Quit(); [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel); $excel = $null',
               '[GC]::Collect(); [GC]::WaitForPendingFinalizers() }',
               'Write-Output "DONE"', '}', '', '']
    cmd = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10', '--', host,
           'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    proc.stdin.write('\n'.join(script).encode())
    proc.stdin.close()
    lines = queue.Queue()
    threading.Thread(target=lambda: [lines.put(raw) for raw in proc.stdout] + [lines.put(None)], daemon=True).start()
    pid = None
    while True:
        try:
            raw = lines.get(timeout=60)
        except queue.Empty:
            # A compile error opens a modal VBA dialog that blocks Run. Stop
            # only the Excel this session started.
            proc.kill()
            if pid:
                subprocess.run(cmd[:-1] + [f'powershell.exe -NoProfile -Command "Stop-Process -Id {pid} -Force"'], timeout=60)
            yield ('HUNG', None)
            return
        if raw is None:
            break
        line = raw.decode(errors='replace').rstrip('\r\n')
        kind, _, value = line.partition('\t')
        if kind == 'PID':
            pid = int(value)
        elif kind == 'VERSION':
            print('Excel', value, flush=True)
        elif kind in ('START', 'DONE') or kind.isdigit():
            yield (kind, value)
    proc.wait(timeout=60)


def run_excel(host, items, size=25):
    found = {}
    pending = [items[k:k+size] for k in range(0, len(items), size)]
    while pending:
        current = None
        finished = False
        for kind, value in session(host, pending):
            if kind == 'START':
                current = int(value)
            elif kind == 'DONE':
                finished = True
            elif kind == 'HUNG':
                break
            else:
                found[int(kind)] = base64.b64decode(value).decode('utf-8')
                if len(found) % 100 == 0:
                    print(f'{len(found)} results', flush=True)
        if finished:
            break
        if current is None:
            sys.exit('Excel session failed to start')
        hung = [(i, e) for i, e in pending[current] if i not in found]
        rest = [c for g in pending[current+1:] for c in g]
        if len(pending[current]) == 1:
            found[hung[0][0]] = 'COMPILE'
            hung = []
        pending = [[c] for c in hung] + [rest[k:k+size] for k in range(0, len(rest), size)]
    return found


def main():
    parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument('--host')
    parser.add_argument('--list', action='store_true', help='print the cases without contacting Excel')
    parser.add_argument('--probe', help='evaluate the given expressions in Excel and print the results')
    args = parser.parse_args()
    items = list(enumerate(cases()))
    if args.probe:
        items = list(enumerate(args.probe.split(' ;;; ')))
    if args.list:
        for i, c in items:
            print(i, c)
        return
    host = args.host or os.environ.get('EXCEL_SSH_HOST') or subprocess.run(
        ['git', 'config', '--get', 'sheets.excelHost'], capture_output=True, text=True, cwd=root).stdout.strip()
    if not host:
        sys.exit('Configure the Windows lab with git config --local sheets.excelHost user@host')
    found = run_excel(host, items)
    if args.probe:
        for i, expr in items:
            print(f'{expr}\t{found.get(i)}')
        return
    rows = ['expression\texpected']
    compile_errors = 0
    for i, expr in items:
        r = found.get(i)
        if r is None or r.startswith('COMPILE'):
            compile_errors += 1
            print('skipped', expr, r, file=sys.stderr)
            continue
        rows.append(f'{escape(expr)}\t{escape(r)}')
    fixture.write_text('\n'.join(rows) + '\n', encoding='utf-8')
    print(f'wrote {len(rows) - 1} cases to {fixture.relative_to(root)} ({compile_errors} skipped)')


if __name__ == '__main__':
    main()
