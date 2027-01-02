#!/bin/sh
# Check a Sheets-written .ods on the Windows lab. LibreOffice mode converts
# it to .xlsx and that back to .ods; Excel mode opens it, checks values and
# formulas, and saves it as .ods. Sheets then reads every saved copy.
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
case ${1:---libreoffice} in
    --libreoffice) mode=libreoffice ;;
    --excel) mode=excel ;;
    *) echo "Usage: $0 [--libreoffice|--excel]" >&2; exit 2 ;;
esac
probe='ODS LibreOffice and Excel round trip'
if [ -n "${SHEETS_KEEP_WORK:-}" ]; then work=$SHEETS_KEEP_WORK; mkdir -p "$work"; else work=$(mktemp -d); trap 'rm -rf "$work"' EXIT; fi
export BLOOD_NO_VERDICT_CACHE=1
unset SHEETS_PROBE_IN SHEETS_PROBE_OUT SHEETS_EDIT_OUT SHEETS_EDITED
SHEETS_PROBE_OUT="$work/input.ods" blood test -k "$probe"
python3 - "$host" "$work" "$mode" <<'PY'
import base64
from pathlib import Path
import re
import subprocess
import sys

work = Path(sys.argv[2])
payload = base64.b64encode((work / "input.ods").read_bytes()).decode()
lines = ["& {", "try {", f"$mode = '{sys.argv[3]}'", f"$payload = '{payload}'"]
lines.extend((Path("scripts") / "verify-ods.ps1").read_text().splitlines())
lines.extend(["} catch { Write-Output $_.Exception.Message; Write-Output $_.ScriptStackTrace; exit 1 }", "}", "", ""])
cmd = ["ssh", "-T", "-o", "BatchMode=yes", "-o", "StrictHostKeyChecking=yes",
       "-o", "ConnectTimeout=10", "--", sys.argv[1],
       "powershell.exe -NoLogo -NoProfile -NonInteractive -Command -"]
result = subprocess.run(cmd, input="\n".join(lines).encode(), stdout=subprocess.PIPE, timeout=300)
saved = 0
for line in result.stdout.decode(errors="replace").splitlines():
    if line.startswith("OUTPUT "):
        _, name, data = line.split(" ", 2)
        if not re.fullmatch(r"saved-[a-z]+\.(ods|xlsx)", name):
            sys.exit(f"Unexpected output name {name}")
        (work / name).write_bytes(base64.b64decode(data, validate=True))
        saved += 1
    else:
        print(line)
if result.returncode or not saved:
    sys.exit("Windows ODS verification failed")
PY
for file in "$work"/saved-*; do
    echo "Sheets reads $(basename "$file")"
    SHEETS_PROBE_IN="$file" blood test -k "$probe"
done
