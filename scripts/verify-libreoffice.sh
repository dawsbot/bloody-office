#!/bin/sh
# Counts how many Excel-verified formulas in tests/formulas.txt LibreOffice
# Calc computes the same way. Mismatches are reported, not failures: the run
# exits nonzero only when LibreOffice could not be driven. See tests/README.md.
#   ./scripts/verify-libreoffice.sh          LibreOffice on the Windows lab over SSH
#   ./scripts/verify-libreoffice.sh --local  a local soffice
# LIBREOFFICE_FIXTURES=a,b  subset          LIBREOFFICE_BATCH=12  fixtures per soffice
# LIBREOFFICE_TIMEOUT=3600  seconds a batch LIBREOFFICE_REPORT=file  mismatches as TSV
# LIBREOFFICE_GRAMMAR=ooxml|english         LIBREOFFICE_ENTRY=array|cell
# LIBREOFFICE_PROGRAM=dir   lab folder holding LibreOffice's python.exe
# LIBREOFFICE_CASE_TIMEOUT=60  seconds one formula may run before soffice restarts
# LIBREOFFICE_SOFFICE, LIBREOFFICE_PYTHON   local soffice and its UNO Python
set -eu
cd "$(dirname "$0")/.."
case "${1:-}" in
    "")
        host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
        if [ -z "$host" ]; then
            echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
            exit 1
        fi ;;
    --local) host= ;;
    *) echo "Usage: $0 [--local]" >&2; exit 2 ;;
esac
exec python3 - "$host" <<'PY'
import json
import os
from pathlib import Path
import shutil
import subprocess
import sys

sys.path.insert(0, 'scripts')
import lab_fixtures as lab

host = sys.argv[1]
limit = int(os.environ.get('LIBREOFFICE_TIMEOUT', '3600'))
options = {'grammar': os.environ.get('LIBREOFFICE_GRAMMAR', 'ooxml'),
           'entry': os.environ.get('LIBREOFFICE_ENTRY', 'array'),
           'case_timeout': float(os.environ.get('LIBREOFFICE_CASE_TIMEOUT', '60'))}
if options['grammar'] not in ('ooxml', 'english') or options['entry'] not in ('array', 'cell'):
    sys.exit('LIBREOFFICE_GRAMMAR is ooxml or english; LIBREOFFICE_ENTRY is array or cell')
runnable = lab.select(lab.manifest(), 'LIBREOFFICE_FIXTURES', 'LibreOffice')
runner = Path('scripts/verify-libreoffice.py').read_text(encoding='utf-8')


def local_office():
    soffice = os.environ.get('LIBREOFFICE_SOFFICE') or shutil.which('soffice')
    app = '/Applications/LibreOffice.app/Contents/MacOS/soffice'
    if not soffice and os.path.exists(app):
        soffice = app
    if not soffice:
        sys.exit('No local soffice; install LibreOffice or set LIBREOFFICE_SOFFICE')
    soffice = os.path.realpath(soffice)
    python = os.environ.get('LIBREOFFICE_PYTHON')
    bundled = os.path.join(os.path.dirname(soffice), '..', 'Resources', 'python')
    if not python and os.path.exists(bundled):
        python = bundled  # macOS keeps its own Python in the app bundle
    if not python:
        python = shutil.which('python3')
        if not python or subprocess.call([python, '-c', 'import uno'], stderr=subprocess.DEVNULL):
            sys.exit('No Python with the uno module; set LIBREOFFICE_PYTHON')
    return soffice, python


if host:
    cmd = lab.ssh_powershell(host)
    soffice = None
    where = 'the Windows lab'
else:
    soffice, python = local_office()
    cmd = [python, '-']
    where = soffice


def payload(batch):
    job = dict(options, soffice=soffice,
               fixtures={n: Path(f'tests/{n}.tsv').read_text(encoding='utf-8') for n in batch})
    source = f"JOB = '{lab.encode(json.dumps(job).encode())}'\n" + runner
    if not host:
        return source.encode()
    # Find LibreOffice's Python on the lab and pipe the runner into it. Nothing
    # is written on the lab except soffice's temporary profile.
    program = os.environ.get('LIBREOFFICE_PROGRAM', '')
    return '\n'.join([
        '& {', 'try {', "$ErrorActionPreference = 'Stop'",
        f"$program = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{lab.encode(program.encode())}'))",
        'if (!$program) {',
        "    $key = Get-ItemProperty -LiteralPath 'HKLM:\\SOFTWARE\\LibreOffice\\UNO\\InstallPath' -ErrorAction SilentlyContinue",
        "    if ($key) { $program = $key.'(default)' }",
        '}',
        "if (!$program) { $program = Join-Path $env:ProgramFiles 'LibreOffice\\program' }",
        "$python = Join-Path $program 'python.exe'",
        'if (!(Test-Path -LiteralPath $python)) { throw "No LibreOffice Python at $python (set LIBREOFFICE_PROGRAM)" }',
        f"$source = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{lab.encode(source.encode())}'))",
        '$OutputEncoding = New-Object Text.UTF8Encoding $false',
        '$source | & $python -',
        'if ($LASTEXITCODE) { throw "LibreOffice Python exited with $LASTEXITCODE" }',
        '} catch { Write-Output $_.Exception.Message; exit 1 }', '}', '', '']).encode()


def shown(value):
    # One line per mismatch, also when a result holds a tab or line break.
    return str(value).replace('\\', '\\\\').replace('\t', '\\t').replace('\n', '\\n').replace('\r', '\\r')


results = {}
mismatches = []
for batch in lab.batches(runnable, 'LIBREOFFICE_BATCH'):
    done = []

    def handle(line):
        kind, _, rest = line.partition(' ')
        if kind == 'FIXTURE':
            r = json.loads(rest)
            results[r['name']] = (r['matched'], r['total'])
            print(f"{r['name']}.tsv matched {r['matched']} of {r['total']}", flush=True)
        elif kind == 'CASE':
            c = json.loads(rest)
            mismatches.append(c)
            print(f"  {c['fixture']} case {c['case']} {shown(c['formula'])} expected {shown(c['expected'])}"
                  f" LibreOffice {shown(c['libreoffice'])}", flush=True)
        elif kind == 'DONE':
            done.append(True)
        elif kind == 'INFO':
            print(rest, flush=True)
        else:
            print(line, flush=True)

    code, timed_out = lab.stream(cmd, payload(batch), limit, handle)
    if timed_out:
        sys.exit(f'LibreOffice run timed out after {limit} seconds in {batch} (set LIBREOFFICE_TIMEOUT to allow longer)')
    missing = [n for n in batch if n not in results]
    if code or not done or missing:
        sys.exit(f'LibreOffice run on {where} failed in {batch}' + (f'; no result for {missing}' if missing else ''))

report = os.environ.get('LIBREOFFICE_REPORT')
if report:
    with open(report, 'w', encoding='utf-8') as f:
        f.write('fixture\tcase\tformula\texpected\tlibreoffice\n')
        for c in mismatches:
            f.write('\t'.join(shown(c[k]) if k != 'case' else str(c[k])
                              for k in ('fixture', 'case', 'formula', 'expected', 'libreoffice')) + '\n')
matched = sum(m for m, _ in results.values())
total = sum(t for _, t in results.values())
whole = sum(1 for m, t in results.values() if m == t)
share = 100 * matched / total if total else 0
print(f'LibreOffice matched {matched} of {total} Excel-verified formulas ({share:.2f}%) in {len(results)} fixtures;'
      f' {whole} fixtures matched completely', flush=True)
PY
