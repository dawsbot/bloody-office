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
import os
from pathlib import Path
import re
import sys

sys.path.insert(0, 'scripts')
import lab_fixtures as lab

# Pass data separately from the PowerShell source. Leave no files on the lab PC.
names = (['ets_benchmark', 'ets_extended', 'ets_validation', 'ets_holdout', 'ets_automatic'] if sys.argv[2] == '--forecast'
         else lab.manifest())
# EXCEL_FIXTURES=a,b limits the run to those fixtures.
runnable = lab.select(names, 'EXCEL_FIXTURES', 'desktop Excel')
cmd = lab.ssh_powershell(sys.argv[1])
limit = int(os.environ.get('EXCEL_TIMEOUT', '3600'))

def run_batch(batch):
    lines = ['& {', 'try {', '$fixtures = [ordered]@{}']
    for name in batch:
        raw = Path(f'tests/{name}.tsv').read_bytes()
        lines.append(f"$fixtures['{name}'] = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{lab.encode(raw)}')) -split '\\r?\\n'")
    lines.extend(Path('scripts/verify-excel.ps1').read_text().splitlines())
    lines.extend(['} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }',
                  'Write-Output "Excel batch complete"', '}', '', ''])
    # Stream Excel's lines as they arrive so a stalled fixture is visible.
    seen = []
    def show(line):
        seen.append(line)
        print(line, flush=True)
    code, timed_out = lab.stream(cmd, '\n'.join(lines).encode(), limit, show)
    if timed_out:
        sys.exit(f'Excel verification timed out after {limit} seconds in {batch} (set EXCEL_TIMEOUT to allow longer)')
    if 'Excel batch complete' in seen and not code:
        return 0
    # A batch with mismatches throws after reporting them; keep going.
    for line in seen:
        m = re.match(r'(\d+) Excel compatibility checks failed', line)
        if m:
            return int(m.group(1))
    sys.exit('Windows Excel verification failed')

bad = 0
# One long Excel session stalls after about 50 fixtures, so each batch gets
# a fresh Excel. EXCEL_BATCH sets the batch size.
for batch in lab.batches(runnable, 'EXCEL_BATCH'):
    bad += run_batch(batch)
if bad:
    sys.exit(f'{bad} Excel compatibility checks failed')
print('Excel verification complete', flush=True)
PY
