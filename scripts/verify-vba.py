"""Compare static VBA parse results in the two packaged desktop applications."""
import argparse
import base64
import hashlib
import json
from pathlib import Path
import subprocess

root = Path(__file__).resolve().parents[1]
parser = argparse.ArgumentParser(description=__doc__)
parser.add_argument('--host', help='Windows lab SSH destination')
parser.add_argument('--mac', type=Path, default=root/'dist/Sheets.app/Contents/MacOS/BloodySheets')
args = parser.parse_args()
cases = [(root/'tests/vba/Invoice.bas', 0), (root/'tests/vba/Incomplete.bas', 1),
         (root/'build/Inspection.xlsm', 0), (root/'tests/vba/Entry.frm', 0),
         (root/'tests/vba/Receipt.cls', 0), (root/'tests/vba/Records.bas', 0),
         (root/'tests/vba/Platforms.bas', 0), (root/'tests/vba/Loops.bas', 0)]
script = [r'''& {
$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
try {
    [void][IO.Directory]::CreateDirectory($dir)
    $exe = Join-Path $HOME 'BloodyOfficeBench\Sheets.exe'
''']
if args.host:
    digest = hashlib.sha256((root/'dist/Sheets.exe').read_bytes()).hexdigest()
    script.append(f"if ((Get-FileHash $exe).Hash -ne '{digest}') {{ throw 'Wrong executable' }}")

for i, (path, expected) in enumerate(cases):
    source = path.read_bytes()
    result = subprocess.run([args.mac, '--parse-vba', path], capture_output=True, timeout=25)
    if result.returncode != expected or source != path.read_bytes():
        raise RuntimeError(f'Failed static parse for {path.name}: {result.stderr[:250]!r}')
    modules = json.loads(result.stdout)
    names = [m['statements'][index]['name'] for m in modules for index in m['procedures']]
    errors = [d['line'] for m in modules for d in m['lex']['diagnostics']]
    if names != [['Total', 'Demo'], ['Broken', 'Later'], ['Answer', 'Show'], ['Field_Change'], ['Amount', 'Amount'], ['InspectRecords', 'InspectLayout'], ['PlatformName'], ['InspectLoops']][i] or sorted(errors) != [[], [4, 5], [], [], [], [], [], []][i]:
        raise RuntimeError(f'Unexpected parse {names}, diagnostics on lines {errors}')
    if [m['class_module'] for m in modules] != [[False], [False], [False, True], [True], [True], [False], [False], [False]][i]:
        raise RuntimeError(f'Wrong module type in {path.name}')
    for m in modules:
        if len(m['project']['links']) != len(m['bindings']['references']):
            raise RuntimeError('Missing project reference links')
    if i == 2 and [m['name'] for m in modules] != ['Example', 'Sheet1']:
        raise RuntimeError('Expected two synthetic XLSM modules')
    if i == 2:
        links = modules[1]['project']['links']
        refs = modules[1]['bindings']['references']
        targets = [(link['module'], link['definition']) for link, ref in zip(links, refs)
                   if ref['name'] == 'Answer' and link['status'] == 'Project']
        if targets != [(0, 0)]:
            raise RuntimeError(f'Wrong definition for Answer() in Sheet1: {targets}')
    if path.name == "Platforms.bas":
        blocks = [s for s in modules[0]["statements"] if s["kind"] == "Directive"]
        if [s["name"] for s in blocks] != ["#CONST", "#IF", "#ELSEIF", "#ELSE", "#END"]:
            raise RuntimeError("Missing conditional compilation statements")
        if blocks[0]["compiler_constant"] != "DebugBuild" or len(blocks[1]["expressions"][0]["nodes"]) != 3:
            raise RuntimeError("Missing compiler directive syntax")
        if blocks[2]["directive_head"] != blocks[4]["mate"] or blocks[3]["directive_head"] != blocks[4]["mate"]:
            raise RuntimeError("Incorrect conditional compilation branch links")
    if path.name == "Loops.bas":
        statements = modules[0]["statements"]
        exits = [statements[s["exit_block"]]["kind"] for s in statements if s["kind"] == "Exit"]
        if exits != ["For", "Do", "Sub"]:
            raise RuntimeError(f"Incorrect enclosing blocks {exits}")
        roles = {s["kind"]: s["loop_syntax"] for s in statements}
        if roles["For"]["step"] != 2 or roles["For Each"]["collection"] != 0:
            raise RuntimeError("Missing loop control expressions")
        if roles["Loop"]["condition_kind"] != "Until" or roles["While"]["position"] != "Before":
            raise RuntimeError("Wrong loop condition")
    if path.name == "Records.bas":
        statements = modules[0]["statements"]
        ops = [s["kind"] for s in statements if s["file_syntax"] is not None]
        if ops != ["OPEN", "INPUT", "LINE INPUT", "CLOSE", "OPEN", "GET", "SEEK", "GET", "CLOSE"]:
            raise RuntimeError(f"Unexpected I/O operations {ops}")
        reads = [s["file_syntax"]["roles"] for s in statements if s["kind"] == "GET"]
        if reads != [["Handle", "Record", "Destination"], ["Handle", "Destination"]]:
            raise RuntimeError("Missing file argument roles")
    print(f'Mac verified {path.name} with {len(names)} procedures and {len(errors)} syntax diagnostics')
    data = base64.b64encode(source).decode()
    signature = hashlib.sha256(result.stdout).hexdigest()
    script.append(f'''
    $inputPath = Join-Path $dir '{path.name}'
    $out = Join-Path $dir 'result{i}.json'
    [IO.File]::WriteAllBytes($inputPath,[Convert]::FromBase64String('{data}'))
    $before = (Get-FileHash $inputPath).Hash
    $p = Start-Process $exe -ArgumentList '--parse-vba','{path.name}' -WorkingDirectory $dir -PassThru -RedirectStandardOutput $out
    $handle = $p.Handle
    if (!$p.WaitForExit(25000)) {{ $p.Kill(); throw 'Parser timed out' }}
    $p.WaitForExit()
    if ($p.ExitCode -ne {expected}) {{ throw "Unexpected parser exit $($p.ExitCode)" }}
    if ($before -ne (Get-FileHash $inputPath).Hash) {{ throw 'Input changed' }}
    $json = [IO.File]::ReadAllText($out).TrimEnd([char]13,[char]10)
    $bytes = [Text.Encoding]::UTF8.GetBytes($json)
    $hash = [BitConverter]::ToString([Security.Cryptography.SHA256]::Create().ComputeHash($bytes)).Replace('-','')
    if ($hash -ne '{signature}') {{ throw 'Parse tree mismatch for {path.name}' }}
    Write-Output 'Windows verified {path.name}'
''')
script.append(r'''
    Write-Output 'Static VBA verification complete'
} catch {
    Write-Output $_.Exception.Message
    exit 1
} finally {
    if (Test-Path $dir) { Remove-Item -LiteralPath $dir -Recurse -Force }
}
}

''')
if args.host:
    result = subprocess.run(['ssh','-T','-o','BatchMode=yes','-o','ConnectTimeout=10','--',args.host,
                             'powershell.exe -NoProfile -NonInteractive -Command -'],
                            input='\n'.join(script).encode(),stdout=subprocess.PIPE,timeout=100)
    print(result.stdout.decode(errors='replace'))
    if result.returncode or b'Static VBA verification complete' not in result.stdout:
        raise SystemExit('Windows parser verification failed')
