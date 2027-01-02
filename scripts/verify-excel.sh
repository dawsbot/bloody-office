#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
case "${1:-}" in
    "") blood test -k compatibility --show-output ;;
    --forecast) blood test -k "ETS forecast" --show-output ;;
    *) echo "Usage: $0 [--forecast]" >&2; exit 2 ;;
esac
exec python3 - "$host" "${1:-}" <<'PY'
import base64
import os
from pathlib import Path
import subprocess
import sys

def encode(data):
    return base64.b64encode(data).decode('ascii')

# Pass data separately from the PowerShell source. Leave no files on the lab PC.
lines = ['& {', 'try {', '$fixtures = [ordered]@{}']
native_only = set(Path('tests/native-only.txt').read_text().splitlines())
names = (['ets_benchmark', 'ets_extended', 'ets_validation', 'ets_holdout', 'ets_automatic'] if sys.argv[2] == '--forecast'
         else Path('tests/formulas.txt').read_text().splitlines())
for name in names:
    if name in native_only:
        print(f"{name}.tsv excluded from desktop Excel comparison (native only)", flush=True)
        continue
    if not name.isidentifier():
        sys.exit("Invalid fixture name")
    raw = Path(f'tests/{name}.tsv').read_bytes()
    lines.append(f"$fixtures['{name}'] = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{encode(raw)}')) -split '\\r?\\n'")
lines.extend(Path('scripts/verify-excel.ps1').read_text().splitlines())
lines.extend(['} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }',
              'Write-Output "Excel verification complete"', '}', '', ''])
cmd = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10',
       '-o', 'StrictHostKeyChecking=yes', '--', sys.argv[1],
       'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
limit = int(os.environ.get('EXCEL_TIMEOUT', '3600'))
try:
    result = subprocess.run(cmd, input='\n'.join(lines).encode(), stdout=subprocess.PIPE, timeout=limit)
except subprocess.TimeoutExpired:
    sys.exit(f'Excel verification timed out after {limit} seconds (set EXCEL_TIMEOUT to allow longer)')
output = result.stdout.decode(errors='replace').replace('\r', '')
print(output, end='')
if result.returncode or 'Excel verification complete' not in output.splitlines():
    sys.exit('Windows Excel verification failed')
PY
