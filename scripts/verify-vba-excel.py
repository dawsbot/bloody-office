"""Run tests/vba_excel/Cases.bas in desktop Excel on the Windows lab.

Each Function Checknnn runs in a fresh one-sheet workbook with the Describe and
Cases modules injected through VBProject. Its returned text (or the COM
error) is compared with tests/vba_excel/expected.tsv, which the native test
"VBA Excel fixtures" replays through the Sheets interpreter.

  python3 scripts/verify-vba-excel.py           compare with expected.tsv
  python3 scripts/verify-vba-excel.py --write   record Excel's answers

The host comes from EXCEL_SSH_HOST or `git config sheets.excelHost`; it is
never written to the repository. Nothing is left on the lab PC.
"""
import argparse
import base64
import os
from pathlib import Path
import queue
import re
import subprocess
import sys
import threading

root = Path(__file__).resolve().parents[1]
fixtures = root / 'tests/vba_excel'
parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
parser.add_argument('--write', action='store_true', help='rewrite expected.tsv from Excel')
parser.add_argument('--missing', action='store_true', help='with --write, run only cases expected.tsv lacks')
parser.add_argument('cases', nargs='*', help='only these case names')
args = parser.parse_args()

host = os.environ.get('EXCEL_SSH_HOST') or subprocess.run(
    ['git', 'config', '--get', 'sheets.excelHost'], cwd=root, capture_output=True, text=True).stdout.strip()
if not host:
    sys.exit('Configure the Windows lab with git config --local sheets.excelHost user@host')

def module(name):
    text = (fixtures / name).read_text()
    # VBComponents.Add + AddFromString takes code without the Attribute header.
    return '\r\n'.join(line for line in text.splitlines() if not line.startswith('Attribute VB_'))

cases_source = (fixtures / 'Cases.bas').read_text()
names = re.findall(r'^Function (Check\d+)\(\)', cases_source, re.M)
if args.cases:
    names = [n for n in names if n in args.cases]
# Inject each case alone (with the shared helpers) so a compile error in one
# case cannot stop the others from running.
bodies = {m.group(1): m.group(0) for m in re.finditer(r'^Function (\w+)\(.*?^End Function$', cases_source, re.M | re.S)}
shared = '\r\n'.join(body for name, body in bodies.items() if not re.fullmatch(r'Check\d+', name))
def case_module(name):
    return (shared + '\r\n\r\n' + bodies[name]).replace('\r\n', '\n').replace('\n', '\r\n')

def b64(text):
    return base64.b64encode(text.encode()).decode()

def powershell(batch):
    lines = ['& {', "$ErrorActionPreference = 'Stop'",
             f"$describe = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b64(module('Describe.bas'))}'))",
             '$cases = @{}']
    lines += [f"$cases['{n}'] = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b64(case_module(n))}'))" for n in batch]
    lines.append(f"$names = @({', '.join(repr(n) for n in batch)})")
    lines.append(RUNNER)
    return '\n'.join(lines + ['}', '', ''])

RUNNER = r'''
Add-Type -Namespace Lab -Name Win -MemberDefinition '[DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr h, out uint p);'
$excel = $null
function Start-Excel {
    $app = New-Object -ComObject Excel.Application
    $app.Visible = $false
    $app.DisplayAlerts = $false
    $app.SheetsInNewWorkbook = 1
    $id = [uint32]0
    [void][Lab.Win]::GetWindowThreadProcessId([IntPtr]$app.Hwnd, [ref]$id)
    $script:excelPid = $id
    Write-Output ("PID " + $id)
    return $app
}
function Stop-Excel($app) {
    if ($app) {
        try { foreach ($b in @($app.Workbooks)) { $b.Close($false) } } catch { }
        try { $app.Quit() } catch { }
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($app)
    }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
    # Quit leaves the process alive while PowerShell still holds COM wrappers;
    # end this run's own instance so the lab does not fill with them.
    $p = Get-Process -Id $script:excelPid -ErrorAction SilentlyContinue
    if ($p -and -not $p.WaitForExit(20000)) { Stop-Process -Id $script:excelPid -ErrorAction SilentlyContinue }
}
function Invoke-Case($app, $name) {
    $book = $app.Workbooks.Add()
    if (-not $book.VBProject) { throw 'No VBProject on the new workbook' }
    $book.VBProject.VBComponents.Add(1).CodeModule.AddFromString($describe)
    $component = $book.VBProject.VBComponents.Add(1)
    $component.Name = 'Cases'
    $component.CodeModule.AddFromString($cases[$name])
    [void]$book.Worksheets(1).Activate()
    [void]$book.Worksheets(1).Range('A1').Select()
    try {
        $text = [string]$app.Run($name)
    } catch {
        $inner = $_.Exception.InnerException
        if ($inner) { $text = 'COM: ' + $inner.Message } else { $text = 'COM: ' + $_.Exception.Message }
    }
    $app.DisplayAlerts = $false
    $app.Calculation = -4105
    $app.StatusBar = $false
    $book.Close($false)
    return $text
}
try {
    foreach ($name in $names) {
        Write-Output ("START " + $name)
        # A fresh Excel per case: some cases leave the instance unable to add
        # VBA projects, and a stuck case then costs only itself.
        $excel = @(Start-Excel)
        Write-Output $excel[0]
        $app = $excel[-1]
        try {
            $text = Invoke-Case $app $name
        } catch {
            $text = 'HOST: ' + $_.Exception.Message
        }
        Stop-Excel $app
        $excel = $null
        Write-Output ("CASE " + $name + " " + [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($text)))
    }
    Write-Output 'VBA Excel batch complete'
} catch {
    Write-Output ("FAILED " + $_.Exception.Message + " " + $_.InvocationInfo.PositionMessage)
} finally {
    if ($excel) { Stop-Excel $excel[-1] }
}
'''

SSH = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10', '--', host,
       'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
CASE_SECONDS = 240

def stop_pid(pid):
    # Only the Excel instance this run started, identified by its window.
    script = f"& {{ Stop-Process -Id {int(pid)} -ErrorAction SilentlyContinue }}\n\n\n"
    subprocess.run(SSH, input=script.encode(), stdout=subprocess.DEVNULL, timeout=60)

def run_batch(batch, answers):
    proc = subprocess.Popen(SSH, stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    proc.stdin.write(powershell(batch).encode())
    proc.stdin.close()
    lines = queue.Queue()
    def pump():
        for raw in proc.stdout:
            lines.put(raw)
        lines.put(None)
    threading.Thread(target=pump, daemon=True).start()
    pid, current = None, None
    while True:
        try:
            raw = lines.get(timeout=CASE_SECONDS)
        except queue.Empty:
            proc.kill()
            print(f'{current}: no answer within {CASE_SECONDS}s; stopping its Excel', flush=True)
            if pid:
                stop_pid(pid)
            if current:
                answers[current] = 'TIMEOUT'
            return
        if raw is None:
            proc.wait()
            return
        line = raw.decode(errors='replace').rstrip('\r\n')
        if line.startswith('PID '):
            pid = line[4:]
        elif line.startswith('START '):
            current = line[6:]
        elif line.startswith('CASE '):
            _, name, data = (line.split(' ', 2) + [''])[:3]
            answers[name] = base64.b64decode(data).decode('utf-8', 'replace')
            print(f'{name} done', flush=True)
            if args.write:
                record({name: answers[name]})
        elif line.strip() and line != 'VBA Excel batch complete':
            print(line, flush=True)

def escape(text):
    return text.replace('\\', '\\\\').replace('\t', '\\t').replace('\n', '\\n')

expected_path = fixtures / 'expected.tsv'

def stored_answers():
    if not expected_path.exists():
        return {}
    return dict(line.split('\t', 1) for line in expected_path.read_text().splitlines() if '\t' in line)

def record(new):
    # Written after every case so an interrupted run keeps what it measured.
    old = stored_answers()
    for name, text in new.items():
        if text != 'TIMEOUT':
            old[name] = escape(text)
    order = re.findall(r'^Function (Check\d+)\(\)', cases_source, re.M)
    expected_path.write_text(''.join(f'{n}\t{old[n]}\n' for n in order if n in old))

if args.missing:
    names = [n for n in names if n not in stored_answers()]
answers = {}
while True:
    left = [n for n in names if n not in answers]
    if not left:
        break
    run_batch(left, answers)
    if [n for n in names if n not in answers] == left:
        sys.exit(f'Excel run made no progress at {left[0]}')

if args.write:
    print(f'Recorded {len(answers)} Excel answers in {expected_path.relative_to(root)}')
else:
    stored = stored_answers()
    wrong = [n for n in names if stored.get(n) != escape(answers.get(n, '<missing>'))]
    for n in wrong:
        print(f'{n}: expected.tsv {stored.get(n)!r} but Excel {escape(answers.get(n, "<missing>"))!r}')
    print(f'Excel matched expected.tsv in {len(names) - len(wrong)}/{len(names)} cases')
    if wrong:
        sys.exit(1)
