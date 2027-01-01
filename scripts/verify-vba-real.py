"""Run the business macros in tests/vba_real in desktop Excel on the Windows lab.

Each case folder holds modules (.bas, .cls), the workbook before the run
(input.txt), optional dialog replies (script.txt) and the cells expected
afterwards (expected.txt). The expected values were worked out by hand; this
script measures them. For every case it builds a fresh workbook with the
input cells, adds the modules through VBProject, runs Main and compares each
expected cell's Text (after AutoFit, so numbers are not shown as ####) with
expected.txt.

MsgBox and InputBox are replaced by a module that answers from script.txt and
records the prompts, since nobody can click them over SSH. Cases that drive
a UserForm need a person and are skipped (run them by hand, see
tests/vba_real/README.md), as is 07_import_denied, whose expected errors come
from the Sheets sandbox and differ from Excel by design.

  python3 scripts/verify-vba-real.py              compare with expected.txt
  python3 scripts/verify-vba-real.py 01_region_summary 09_aging_buckets
  python3 scripts/verify-vba-real.py --write      record Excel's text in expected.txt

The host comes from EXCEL_SSH_HOST or `git config sheets.excelHost`; it is
never written to the repository. Nothing is left on the lab PC.
"""
import argparse
import base64
import json
import os
from pathlib import Path
import re
import subprocess
import sys

root = Path(__file__).resolve().parents[1]
cases_dir = root / 'tests/vba_real'
parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
parser.add_argument('--write', action='store_true', help="rewrite expected.txt values with Excel's text")
parser.add_argument('cases', nargs='*', help='only these case folders')
args = parser.parse_args()

SANDBOX_ONLY = {'07_import_denied'}
CASE_SECONDS = 240

SHIM = r'''
Private answers As Collection
Private shown As String

Public Sub ScriptedDialogsSetup(ByVal lines As String)
    Dim parts As Variant, i As Long
    Set answers = New Collection
    shown = ""
    If Len(lines) = 0 Then Exit Sub
    parts = Split(lines, vbLf)
    For i = LBound(parts) To UBound(parts)
        If Len(parts(i)) > 0 Then answers.Add parts(i)
    Next i
End Sub

Private Function NextAnswer(ByVal kind As String, ByVal fallback As String) As String
    Dim a As String
    NextAnswer = fallback
    If answers Is Nothing Then Exit Function
    If answers.Count = 0 Then Exit Function
    a = answers(1)
    If LCase$(Left$(a, Len(kind) + 1)) = kind & " " Then
        answers.Remove 1
        NextAnswer = Mid$(a, Len(kind) + 2)
    ElseIf LCase$(a) = kind Then
        answers.Remove 1
    End If
End Function

Private Sub Record(ByVal prompt As String)
    If Len(shown) > 0 Then shown = shown & " | "
    shown = shown & prompt
End Sub

Public Function MsgBox(Prompt, Optional Buttons = 0, Optional Title, Optional HelpFile, Optional Context) As VbMsgBoxResult
    Record CStr(Prompt)
    MsgBox = CLng(NextAnswer("msgbox", "1"))
End Function

Public Function InputBox(Prompt, Optional Title, Optional Default, Optional XPos, Optional YPos, Optional HelpFile, Optional Context) As String
    Record CStr(Prompt)
    InputBox = NextAnswer("input", "")
End Function

Public Function ScriptedDialogsShown() As String
    ScriptedDialogsShown = shown
End Function
'''


def lines_of(path):
    if not path.exists():
        return []
    return [l for l in path.read_text().replace('\r\n', '\n').split('\n') if l.strip() and not l.startswith('#')]


def pages_of(path):
    pages = []
    for line in lines_of(path):
        if '=' not in line:
            pages.append({'name': line.strip(), 'cells': []})
            continue
        if not pages:
            pages.append({'name': 'Sheet1', 'cells': []})
        addr, text = line.split('=', 1)
        pages[-1]['cells'].append([addr.strip(), text])
    return pages or [{'name': 'Sheet1', 'cells': []}]


def module_code(path):
    # AddFromString takes the code without the header and Attribute lines.
    text = path.read_text().replace('\r\n', '\n')
    if path.suffix == '.cls':
        text = re.sub(r'^VERSION 1\.0 CLASS\nBEGIN\n.*?\nEND\n', '', text, flags=re.S)
    code = [l for l in text.split('\n') if not l.startswith('Attribute VB_')]
    name = re.search(r'^Attribute VB_Name = "([^"]+)"', text, re.M).group(1)
    return name, '\r\n'.join(code)


def case_spec(name):
    d = cases_dir / name
    modules = []
    for f in sorted(d.iterdir()):
        if f.suffix in ('.bas', '.cls'):
            mod, code = module_code(f)
            modules.append({'name': mod, 'kind': 2 if f.suffix == '.cls' else 1, 'code': code})
    expected = []
    for line in lines_of(d / 'expected.txt'):
        key, want = line.split('\t', 1)
        expected.append([key, want.replace('\\n', '\n').replace('\\t', '\t')])
    return {'name': name, 'pages': pages_of(d / 'input.txt'), 'modules': modules,
            'script': '\n'.join(lines_of(d / 'script.txt')), 'expected': expected}


def needs_person(name):
    d = cases_dir / name
    if any(f.suffix == '.frm' for f in d.iterdir()):
        return True
    return any(not re.match(r'(msgbox|input)\b', l, re.I) for l in lines_of(d / 'script.txt'))


RUNNER = r'''
$spec = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String($data)) | ConvertFrom-Json
Add-Type -Namespace Lab -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$app = New-Object -ComObject Excel.Application
$app.Visible = $false
$app.DisplayAlerts = $false
$app.SheetsInNewWorkbook = 1
$id = [uint32]0
[void][Lab.Win]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$id)
$result = @{}
try {
    $book = $app.Workbooks.Add()
    for ($i = 0; $i -lt $spec.pages.Count; $i++) {
        if ($i -eq 0) { $ws = $book.Worksheets(1) } else { $ws = $book.Worksheets.Add([Type]::Missing, $book.Worksheets($book.Worksheets.Count)) }
        $ws.Name = $spec.pages[$i].name
        foreach ($cell in $spec.pages[$i].cells) { $ws.Range($cell[0]).Formula = $cell[1] }
    }
    [void]$book.Worksheets(1).Activate()
    $shim = $book.VBProject.VBComponents.Add(1)
    $shim.Name = 'ScriptedDialogs'
    $shim.CodeModule.AddFromString($shimCode)
    foreach ($m in $spec.modules) {
        $c = $book.VBProject.VBComponents.Add([int]$m.kind)
        $c.Name = $m.name
        $c.CodeModule.AddFromString($m.code)
    }
    [void]$app.Run('ScriptedDialogsSetup', [string]$spec.script)
    $result['error'] = '0'
    try { [void]$app.Run('Main') } catch {
        $inner = $_.Exception.InnerException
        $result['error'] = 'COM: ' + $(if ($inner) { $inner.Message } else { $_.Exception.Message })
    }
    $result['dialogs'] = [string]$app.Run('ScriptedDialogsShown')
    $names = @()
    foreach ($ws in $book.Worksheets) { $names += $ws.Name; [void]$ws.UsedRange.Columns.AutoFit() }
    $result['sheets'] = $names -join ','
    foreach ($e in $spec.expected) {
        $key = $e[0]
        if ($key -match '^(.+)!([A-Z]+[0-9]+)$') {
            try { $result[$key] = [string]$book.Worksheets($matches[1]).Range($matches[2]).Text } catch { $result[$key] = 'HOST: ' + $_.Exception.Message }
        }
    }
    $book.Close($false)
} catch {
    $result['host'] = 'HOST: ' + $_.Exception.Message
} finally {
    try { foreach ($b in @($app.Workbooks)) { $b.Close($false) } } catch { }
    try { $app.Quit() } catch { }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    $p = Get-Process -Id $id -ErrorAction SilentlyContinue
    if ($p -and -not $p.WaitForExit(20000)) { Stop-Process -Id $id -ErrorAction SilentlyContinue }
}
Write-Output ('RESULT ' + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes(($result | ConvertTo-Json -Compress))))
'''


def b64(text):
    return base64.b64encode(text.encode()).decode()


def run_case(host, spec):
    script = '\n'.join(['& {', "$ErrorActionPreference = 'Stop'",
                        f"$data = '{b64(json.dumps(spec))}'",
                        f"$shimCode = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b64(SHIM.replace(chr(10), chr(13) + chr(10)))}'))",
                        RUNNER, '}', '', ''])
    ssh = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10', '--', host,
           'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
    try:
        out = subprocess.run(ssh, input=script.encode(), capture_output=True, timeout=CASE_SECONDS).stdout.decode(errors='replace')
    except subprocess.TimeoutExpired:
        return {'host': 'TIMEOUT'}
    for line in out.splitlines():
        if line.startswith('RESULT '):
            return json.loads(base64.b64decode(line[7:]).decode('utf-8', 'replace'))
    return {'host': 'no result: ' + out[-400:]}


def write_expected(name, measured):
    path = cases_dir / name / 'expected.txt'
    out = []
    for line in path.read_text().split('\n'):
        if '\t' in line and not line.startswith('#'):
            key = line.split('\t', 1)[0]
            if key in measured and key not in ('immediate',):
                line = key + '\t' + measured[key].replace('\\', '\\\\').replace('\t', '\\t').replace('\n', '\\n')
        out.append(line)
    path.write_text('\n'.join(out))


def main():
    host = os.environ.get('EXCEL_SSH_HOST') or subprocess.run(
        ['git', 'config', '--get', 'sheets.excelHost'], cwd=root, capture_output=True, text=True).stdout.strip()
    if not host:
        sys.exit('Configure the Windows lab with git config --local sheets.excelHost user@host')
    names = sorted(d.name for d in cases_dir.iterdir() if (d / 'expected.txt').exists())
    if args.cases:
        names = [n for n in names if n in args.cases]
    failed = 0
    for name in names:
        if name in SANDBOX_ONLY:
            print(f'{name}: skipped, its expected errors come from the Sheets sandbox')
            continue
        if needs_person(name):
            print(f'{name}: skipped, drives a UserForm; check it by hand (tests/vba_real/README.md)')
            continue
        spec = case_spec(name)
        measured = run_case(host, spec)
        if 'host' in measured:
            print(f'{name}: {measured["host"]}')
            failed += 1
            continue
        diffs = []
        for key, want in spec['expected']:
            if key == 'immediate':
                continue
            got = measured.get(key)
            if got is None:
                continue
            if key == 'error' and want == '0' and got != '0':
                diffs.append(f'error: Excel {got}')
            elif key != 'error' and got != want:
                diffs.append(f'{key}: expected [{want}] Excel [{got}]')
        if diffs:
            failed += 1
            print(f'{name}: {len(diffs)} differences')
            for d in diffs:
                print('  ' + d)
        else:
            print(f'{name}: matches Excel')
        if args.write:
            write_expected(name, measured)
    sys.exit(1 if failed else 0)


main()
