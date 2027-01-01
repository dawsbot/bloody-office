#!/usr/bin/env python3
"""Record desktop Excel results for the VBA interpreter conformance fixtures.

Each tests/vba_run/<name>.bas fixture holds many `Public Function Case_<Name>()`
procedures. Every fixture runs in its own unsaved workbook in desktop Excel on
the Windows lab, together with the class modules (tests/vba_run/*.cls) and the
support modules (tests/vba_run/support_*.bas). A generated runner module calls
each case directly under On Error and records Describe(result) or
"Error <number>: <description>". Results go to tests/vba_run/<name>.tsv.

Usage: scripts/verify-vba-run.py [--host user@host] [--check] [fixture ...]

With --check the script compares Excel with the existing TSV files instead of
rewriting them. The host defaults to EXCEL_SSH_HOST or `git config
sheets.excelHost`. Data is passed base64-encoded over SSH; temporary module
files are deleted before the workbook closes, and the workbook is never saved.
"""
import argparse
import base64
import os
from pathlib import Path
import re
import subprocess
import sys

ROOT = Path(__file__).resolve().parent.parent
FIXTURES = ROOT / 'tests' / 'vba_run'

# Describe is defined identically by vba_describe in src/vba_macro.blood.
HARNESS = r'''Attribute VB_Name = "ConformanceHarness"
Option Explicit

Public Function Describe(v As Variant) As String
    If IsArray(v) Then
        Describe = DescribeArray(v)
    ElseIf IsObject(v) Then
        If v Is Nothing Then Describe = "Nothing:" Else Describe = TypeName(v) & ":"
    ElseIf IsEmpty(v) Then
        Describe = "Empty:"
    ElseIf IsNull(v) Then
        Describe = "Null:Null"
    ElseIf IsError(v) Then
        Describe = "Error:" & CStr(v)
    Else
        Describe = TypeName(v) & ":" & CStr(v)
    End If
End Function

Private Function ArrayRank(v As Variant) As Long
    Dim r As Long, x As Long
    On Error GoTo Done
    Do
        x = LBound(v, r + 1)
        r = r + 1
    Loop
Done:
    ArrayRank = r
End Function

Private Function DescribeArray(v As Variant) As String
    Dim rank As Long, d As Long, dims As String, items As String, i As Long, j As Long, k As Long
    rank = ArrayRank(v)
    For d = 1 To rank
        If d > 1 Then dims = dims & ", "
        dims = dims & LBound(v, d) & " To " & UBound(v, d)
    Next
    Select Case rank
    Case 1
        For i = LBound(v, 1) To UBound(v, 1)
            If Len(items) > 0 Then items = items & "|"
            items = items & Describe(v(i))
        Next
    Case 2
        For i = LBound(v, 1) To UBound(v, 1)
            For j = LBound(v, 2) To UBound(v, 2)
                If Len(items) > 0 Then items = items & "|"
                items = items & Describe(v(i, j))
            Next
        Next
    Case 3
        For i = LBound(v, 1) To UBound(v, 1)
            For j = LBound(v, 2) To UBound(v, 2)
                For k = LBound(v, 3) To UBound(v, 3)
                    If Len(items) > 0 Then items = items & "|"
                    items = items & Describe(v(i, j, k))
                Next
            Next
        Next
    Case Is > 3
        items = "rank " & rank
    End Select
    DescribeArray = "Array(" & dims & ")[" & items & "]"
End Function
'''

CASE = re.compile(r'^\s*(?:Public\s+)?Function\s+(Case_\w+)\s*\(\s*\)', re.I | re.M)


def case_names(text):
    names = CASE.findall(text)
    if len(set(n.upper() for n in names)) != len(names):
        sys.exit('Duplicate case names')
    return names


def runner(names):
    lines = ['Attribute VB_Name = "ConformanceRunner"']
    for k, name in enumerate(names):
        lines += [f'Private Function R_{k}() As String', 'On Error GoTo F',
                  f'R_{k} = Describe({name}())', 'Exit Function', 'F:',
                  f'R_{k} = "Error " & Err.Number & ": " & Err.Description', 'End Function']
    # Build the result in chunks so no procedure exceeds VBA's size limit.
    chunks = [names[i:i + 100] for i in range(0, len(names), 100)]
    for c, chunk in enumerate(chunks):
        lines += [f'Private Function Chunk_{c}() As String', 'Dim s As String']
        base = c * 100
        for k, name in enumerate(chunk):
            lines.append(f's = s & "{name}" & Chr(1) & R_{base + k}() & Chr(2)')
        lines += [f'Chunk_{c} = s', 'End Function']
    lines += ['Public Function RunAll() As String', 'Dim s As String']
    lines += [f's = s & Chunk_{c}()' for c in range(len(chunks))]
    lines += ['RunAll = s', 'End Function']
    return '\n'.join(lines) + '\n'


def module_bytes(text):
    """Windows-1252 text with CRLF line ends, as VBComponents.Import expects."""
    text = text.replace('\r\n', '\n').replace('\n', '\r\n')
    return text.encode('cp1252')


def escape(s):
    out = []
    for ch in s:
        if ch == '\\':
            out.append('\\\\')
        elif ch == '\t':
            out.append('\\t')
        elif ch == '\n':
            out.append('\\n')
        elif ch == '\r':
            out.append('\\r')
        elif ord(ch) < 32 or ord(ch) == 127:
            out.append('\\x%02X' % ord(ch))
        else:
            out.append(ch)
    return ''.join(out)


def encode(data):
    return base64.b64encode(data).decode('ascii')


POWERSHELL = r'''
$ErrorActionPreference = 'Stop'
Add-Type -Namespace VbaRun -Name Win32 -MemberDefinition '[DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr hwnd, out int pid);'
foreach ($fixture in $fixtures) {
    # One Excel instance per fixture. A compile error or modal prompt would
    # block Application.Run, so a watchdog ends this instance, and only this
    # one, after the time limit.
    $excel = $null
    $book = $null
    $watchdog = $null
    try {
        $excel = New-Object -ComObject Excel.Application
        $excel.Visible = $false
        $excel.DisplayAlerts = $false
        Write-Output "EXCEL $($excel.Version) $($excel.Build)"
        $excelPid = 0
        [void][VbaRun.Win32]::GetWindowThreadProcessId([IntPtr]$excel.Hwnd, [ref]$excelPid)
        $watchdog = Start-Process powershell.exe -WindowStyle Hidden -PassThru -ArgumentList @('-NoProfile', '-Command', "Wait-Process -Id $excelPid -Timeout $limit -ErrorAction SilentlyContinue; Stop-Process -Id $excelPid -Force -ErrorAction SilentlyContinue")
        $book = $excel.Workbooks.Add()
        $components = $book.VBProject.VBComponents
        foreach ($module in $fixture.Modules) {
            $path = Join-Path $env:TEMP ([Guid]::NewGuid().ToString('N') + $module.Ext)
            try {
                [IO.File]::WriteAllBytes($path, [Convert]::FromBase64String($module.Data))
                [void]$components.Import($path)
            } finally {
                Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue
            }
        }
        Write-Output ("RUNNING " + $fixture.Name)
        $result = $excel.Run("'" + $book.Name + "'!ConformanceRunner.RunAll")
        Write-Output ("RESULT " + $fixture.Name + " " + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes([string]$result)))
    } catch {
        Write-Output ("FAILED " + $fixture.Name + " " + $_.Exception.Message)
    } finally {
        try { if ($book) { $book.Close($false) } } catch {}
        try { if ($excel) { $excel.Quit() } } catch {}
        if ($book) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($book) }
        if ($excel) { [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) }
        if ($watchdog -and !$watchdog.HasExited) { Stop-Process -Id $watchdog.Id -Force -ErrorAction SilentlyContinue }
    }
}
'''


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('--host', default=os.environ.get('EXCEL_SSH_HOST'))
    parser.add_argument('--check', action='store_true', help='compare with existing TSV files instead of writing them')
    parser.add_argument('names', nargs='*')
    opts = parser.parse_args()
    host = opts.host or subprocess.run(['git', 'config', '--get', 'sheets.excelHost'], cwd=ROOT,
                                       capture_output=True, text=True).stdout.strip()
    if not host:
        sys.exit('Configure the Windows lab with git config --local sheets.excelHost user@host')
    support = sorted(FIXTURES.glob('*.cls')) + sorted(FIXTURES.glob('support_*.bas'))
    names = opts.names or sorted(p.stem for p in FIXTURES.glob('*.bas') if not p.stem.startswith('support_'))
    lines = ['& {', 'try {', '$fixtures = @()', '$limit = 25']
    cases = {}
    for name in names:
        if not name.isidentifier():
            sys.exit(f'Invalid fixture name {name}')
        text = (FIXTURES / f'{name}.bas').read_text()
        cases[name] = case_names(text)
        modules = [(FIXTURES / f'{name}.bas', text)] + [(p, p.read_text()) for p in support]
        modules.append((Path('ConformanceHarness.bas'), HARNESS))
        modules.append((Path('ConformanceRunner.bas'), runner(cases[name])))
        items = ', '.join(f"@{{ Ext = '{p.suffix}'; Data = '{encode(module_bytes(t))}' }}" for p, t in modules)
        lines.append(f"$fixtures += @{{ Name = '{name}'; Modules = @({items}) }}")
    lines.extend(POWERSHELL.splitlines())
    lines.extend(['} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }',
                  'Write-Output "VBA run verification complete"', '}', '', ''])
    cmd = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10', '-o', 'StrictHostKeyChecking=yes', '--',
           host, 'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
    try:
        result = subprocess.run(cmd, input='\n'.join(lines).encode(), stdout=subprocess.PIPE, timeout=1200)
    except subprocess.TimeoutExpired:
        sys.exit('Excel VBA verification timed out')
    output = result.stdout.decode(errors='replace').replace('\r', '')
    version = ''
    failed = False
    seen = set()
    for line in output.splitlines():
        if line.startswith('EXCEL '):
            version = line[6:]
            print(f'Excel {version}')
        elif line.startswith('FAILED '):
            print(line)
            failed = True
        elif line.startswith('RESULT '):
            _, name, data = line.split(' ', 2)
            seen.add(name)
            records = [r.split('\x01', 1) for r in base64.b64decode(data).decode('utf-8').split('\x02') if r]
            got = {k: escape(v) for k, v in records}
            if [k for k, _ in records] != cases[name]:
                print(f'{name}: case list from Excel differs from the fixture')
                failed = True
                continue
            tsv = FIXTURES / f'{name}.tsv'
            if opts.check:
                expected = dict(l.split('\t', 1) for l in tsv.read_text().splitlines() if l and not l.startswith('#'))
                diffs = [k for k in cases[name] if expected.get(k) != got[k]]
                for k in diffs:
                    print(f'  {name}.{k}: recorded {expected.get(k)!r}, Excel {got[k]!r}')
                print(f'{name}: {len(cases[name]) - len(diffs)}/{len(cases[name])} cases agree with {tsv.name}')
                failed |= bool(diffs)
            else:
                body = [f'# Desktop Excel {version}, recorded by scripts/verify-vba-run.py']
                body += [f'{k}\t{got[k]}' for k in cases[name]]
                tsv.write_text('\n'.join(body) + '\n')
                print(f'{name}: {len(records)} cases written to {tsv.relative_to(ROOT)}')
        elif line.startswith('RUNNING '):
            print(line, flush=True)
        elif line.strip() and line != 'VBA run verification complete':
            print(line)
    if result.returncode or 'VBA run verification complete' not in output.splitlines() or failed or seen != set(names):
        sys.exit('Excel VBA verification failed')


if __name__ == '__main__':
    main()
