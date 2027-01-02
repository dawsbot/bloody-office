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
import re
from pathlib import Path
import subprocess
import sys
import threading

def encode(data):
    return base64.b64encode(data).decode('ascii')

# Pass data separately from the PowerShell source. Leave no files on the lab PC.
native_only = set(Path('tests/native-only.txt').read_text().splitlines())
names = (['ets_benchmark', 'ets_extended', 'ets_validation', 'ets_holdout', 'ets_automatic'] if sys.argv[2] == '--forecast'
         else Path('tests/formulas.txt').read_text().splitlines())
# EXCEL_FIXTURES=a,b limits the run to those fixtures.
only = [n for n in os.environ.get('EXCEL_FIXTURES', '').split(',') if n]
if only:
    names = [n for n in names if n in only]
runnable = []
for name in names:
    if name in native_only:
        print(f"{name}.tsv excluded from desktop Excel comparison (native only)", flush=True)
        continue
    if not name.isidentifier():
        sys.exit("Invalid fixture name")
    runnable.append(name)
cmd = ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10',
       '-o', 'StrictHostKeyChecking=yes', '--', sys.argv[1],
       'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']
limit = int(os.environ.get('EXCEL_TIMEOUT', '3600'))
# One long Excel session stalls after about 50 fixtures, so each batch gets
# a fresh Excel. EXCEL_BATCH sets the batch size.
size = max(1, int(os.environ.get('EXCEL_BATCH', '12')))

def run_batch(batch):
    lines = ['& {', 'try {', '$fixtures = [ordered]@{}']
    for name in batch:
        raw = Path(f'tests/{name}.tsv').read_bytes()
        lines.append(f"$fixtures['{name}'] = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{encode(raw)}')) -split '\\r?\\n'")
    lines.extend(Path('scripts/verify-excel.ps1').read_text().splitlines())
    lines.extend(['} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }',
                  'Write-Output "Excel batch complete"', '}', '', ''])
    # Stream Excel's lines as they arrive so a stalled fixture is visible.
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    proc.stdin.write('\n'.join(lines).encode())
    proc.stdin.close()
    timer = threading.Timer(limit, proc.kill)
    timer.start()
    seen = []
    for raw in proc.stdout:
        line = raw.decode(errors='replace').rstrip('\r\n')
        seen.append(line)
        print(line, flush=True)
    proc.wait()
    timed_out = not timer.is_alive()
    timer.cancel()
    if timed_out:
        sys.exit(f'Excel verification timed out after {limit} seconds in {batch} (set EXCEL_TIMEOUT to allow longer)')
    if 'Excel batch complete' in seen and not proc.returncode:
        return 0
    # A batch with mismatches throws after reporting them; keep going.
    for line in seen:
        m = re.match(r'(\d+) Excel compatibility checks failed', line)
        if m:
            return int(m.group(1))
    sys.exit('Windows Excel verification failed')

bad = 0
for i in range(0, len(runnable), size):
    bad += run_batch(runnable[i:i + size])
if bad:
    sys.exit(f'{bad} Excel compatibility checks failed')
print('Excel verification complete', flush=True)
PY
