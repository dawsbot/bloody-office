"""Round-trip a macro-enabled workbook between desktop Excel and Sheets.

Excel writes the fixture from scripted, trusted source (--regenerate), Sheets
opens and saves it, rebuilds its VBA project with new module text and saves
a macro-free copy. Through its Visual Basic view Sheets then edits, inserts,
renames and removes modules in the fixture and gives a new workbook its first
project. Excel opens all six files, checks for repairs, reads the modules
through VBProject and runs the macros. Files travel base64 over the
SSH session and the Windows side removes its temporary folder.
"""
import argparse
import base64
import os
from pathlib import Path
import subprocess
import sys
import tempfile

root = Path(__file__).resolve().parents[1]
fixture = root / 'tests/xlsm/Fixture.xlsm'
parser = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
parser.add_argument('--host', help='Windows lab SSH destination (default: EXCEL_SSH_HOST or git config sheets.excelHost)')
parser.add_argument('--regenerate', action='store_true', help='have Excel rewrite tests/xlsm/Fixture.xlsm first')
args = parser.parse_args()
host = args.host or os.environ.get('EXCEL_SSH_HOST') or subprocess.run(
    ['git', 'config', '--get', 'sheets.excelHost'], cwd=root, capture_output=True, text=True).stdout.strip()
if not host:
    sys.exit('Configure the Windows lab with git config --local sheets.excelHost user@host')


def excel(preamble):
    lines = ['& {', *preamble, *(root / 'scripts/verify-xlsm.ps1').read_text().splitlines(), '}', '', '']
    cmd = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'StrictHostKeyChecking=yes', '-o', 'ConnectTimeout=10',
           '--', host, 'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
    result = subprocess.run(cmd, input='\n'.join(lines).encode(), stdout=subprocess.PIPE, timeout=300)
    output = result.stdout.decode(errors='replace').splitlines()
    for line in output:
        if not line.startswith('FIXTURE '):
            print(line)
    if result.returncode:
        sys.exit(f'Windows Excel step failed with exit code {result.returncode}')
    return output


if args.regenerate or not fixture.exists():
    created = [line[8:] for line in excel(["$mode = 'create'"]) if line.startswith('FIXTURE ')]
    if len(created) != 1:
        sys.exit('Excel did not return a fixture')
    fixture.parent.mkdir(parents=True, exist_ok=True)
    fixture.write_bytes(base64.b64decode(created[0], validate=True))
    print(f'Excel wrote {fixture.relative_to(root)} ({fixture.stat().st_size} bytes)')

with tempfile.TemporaryDirectory() as work:
    outputs = {'saved.xlsm': 'SHEETS_XLSM_OUT', 'edited.xlsm': 'SHEETS_XLSM_EDIT_OUT', 'plain.xlsx': 'SHEETS_XLSM_PLAIN_OUT',
               'added.xlsm': 'SHEETS_VBE_ADDED_OUT', 'removed.xlsm': 'SHEETS_VBE_REMOVED_OUT', 'fresh.xlsm': 'SHEETS_VBE_FRESH_OUT'}
    env = dict(os.environ, BLOOD_NO_VERDICT_CACHE='1', SHEETS_XLSM_IN=str(fixture))
    for name, key in outputs.items():
        env[key] = str(Path(work) / name)
    for test in ('Excel xlsm round trip', 'Excel VBA editor round trip'):
        subprocess.run(['blood', 'test', '-k', test], cwd=root, env=env, check=True)
    before = fixture.read_bytes()
    entries = [f"'{name}' = '{base64.b64encode((Path(work) / name).read_bytes()).decode()}'" for name in outputs]
    output = excel(["$mode = 'check'", '$payloads = @{ ' + '; '.join(entries) + ' }'])
    if 'XLSM VERIFIED' not in output:
        sys.exit('Excel did not verify the macro-enabled workbooks')
    if fixture.read_bytes() != before:
        sys.exit('Fixture changed during verification')
print('Macro-enabled workbook verification complete')
