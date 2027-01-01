#!/bin/sh
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT
export BLOOD_NO_VERDICT_CACHE=1
unset SHEETS_PROBE_IN SHEETS_PROBE_OUT
case ${1:-} in
    "") probe='Excel workbook round trip'; runner=verify-workbook.ps1 ;;
    --pivots) probe='Excel pivot axes round trip'; runner=verify-pivots.ps1 ;;
    --slicers) probe='Excel slicers round trip'; runner=verify-slicers.ps1 ;;
    --fonts) probe='Excel font round trip'; runner=verify-fonts.ps1 ;;
    --tabs) probe='Excel tabs round trip'; runner=verify-tabs.ps1 ;;
    *) echo "Usage: $0 [--pivots|--tabs|--slicers|--fonts]" >&2; exit 2 ;;
esac
SHEETS_PROBE_OUT="$work/input.xlsx" blood test -k "$probe"
python3 - "$host" "$work" "$runner" <<'PY'
import base64
from pathlib import Path
import subprocess
import sys

work = Path(sys.argv[2])
payload = base64.b64encode((work / "input.xlsx").read_bytes()).decode()
lines = ["& {", "try {", f"$payload = '{payload}'"]
lines.extend((Path("scripts") / sys.argv[3]).read_text().splitlines())
lines.extend(["} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }", "}", "", ""])
cmd = ["ssh", "-T", "-o", "BatchMode=yes", "-o", "StrictHostKeyChecking=yes",
       "-o", "ConnectTimeout=10", "--", sys.argv[1],
       "powershell.exe -NoLogo -NoProfile -NonInteractive -Command -"]
result = subprocess.run(cmd, input="\n".join(lines).encode(), stdout=subprocess.PIPE, timeout=180)
saved = work / "saved.xlsx"
for line in result.stdout.decode(errors="replace").splitlines():
    if line.startswith("OUTPUT "):
        saved.write_bytes(base64.b64decode(line[7:], validate=True))
    else:
        print(line)
if result.returncode or not saved.exists():
    sys.exit("Windows Excel workbook verification failed")
PY
SHEETS_PROBE_IN="$work/saved.xlsx" blood test -k "$probe"
