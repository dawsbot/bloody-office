"""Materialize identical input modules from the Sheets benchmarks and extra cases."""
from pathlib import Path
import json
import re
import sys

root = Path(__file__).resolve().parents[2]
text = (root / 'src/vba_bench.blood').read_text()
cases = {}
for name, source, expected in re.findall(r'pub fn bench_vba_(\w+)[^\n]*\n\s*vba_benchmark\(mut b,(".*"),([0-9.]+)\)', text):
    cases[name] = (json.loads(source), int(float(expected)))
assert len(cases) == 3
cases['strings'] = ('''Function T() As Double
Dim i As Long, x As Double, s As String
s = "abcdefgh"
For i = 1 To 10000
x = x + Asc(UCase(Mid(s, 1 + (i Mod 8), 1)))
Next i
T = x
End Function''', 685000)
cases['recursion'] = ('''Function T() As Double
T = Fib(18)
End Function
Function Fib(ByVal n As Long) As Long
If n < 2 Then
Fib = n
Else
Fib = Fib(n - 1) + Fib(n - 2)
End If
End Function''', 2584)
cases['classes'] = ('''Function T() As Double
Dim i As Long, obj As Counter
Set obj = New Counter
For i = 1 To 10000
obj.Bump i
Next i
T = obj.Total
End Function''', 50005000)
cases['dictionary'] = ('''Function T() As Double
Dim i As Long, d As Object, x As Double
Set d = CreateObject("Scripting.Dictionary")
For i = 1 To 1000
d.Add CStr(i), i
Next i
For i = 1 To 1000
x = x + d.Item(CStr(i))
Next i
T = x
End Function''', 500500)
cases['worksheet'] = ('''Function T() As Double
Dim i As Long, x As Double
For i = 1 To 1000
Cells(i, 1).Value = i
x = x + Cells(i, 1).Value
Next i
T = x
End Function''', 500500)
if '--extended' in sys.argv:
    from extended import CASES
    cases.update(CASES)
for name, (code, expected) in cases.items():
    folder = Path('cases') / name
    folder.mkdir(exist_ok=True, parents=True)
    (folder/'Work.bas').write_text('Attribute VB_Name = "Work"\nOption Explicit\n' + code +
        f'\nPublic Sub BenchRun()\nIf T() <> {expected}# Then Err.Raise 513\nEnd Sub\n')
    (folder/'expected.txt').write_text(str(expected))
    if name == 'classes':
        (folder/'Counter.cls').write_text('''VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "Counter"
Option Explicit
Public Total As Double
Public Sub Bump(ByVal n As Long)
Total = Total + n
End Sub
''')
