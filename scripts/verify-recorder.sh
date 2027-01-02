#!/bin/sh
# Runs the macro Sheets' recorder writes in the Blood test "Excel recorder
# round trip" in desktop Excel on the Windows lab, and compares the workbook
# Excel ends with against the state Sheets recorded. See tests/README.md.
#   ./scripts/verify-recorder.sh           run the check
#   SHEETS_KEEP_WORK=dir ./scripts/verify-recorder.sh
#                                          keep Recorder.bas, expected.txt and excel.txt in dir
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
if [ -n "${SHEETS_KEEP_WORK:-}" ]; then work=$SHEETS_KEEP_WORK; mkdir -p "$work"; else work=$(mktemp -d); trap 'rm -rf "$work"' EXIT; fi
export BLOOD_NO_VERDICT_CACHE=1
unset SHEETS_PROBE_IN SHEETS_PROBE_OUT
SHEETS_PROBE_OUT="$work" blood test -k 'Excel recorder round trip'
python3 - "$host" "$work" <<'PY'
import base64
from pathlib import Path
import subprocess
import sys

work = Path(sys.argv[2])
def b64(name):
    return base64.b64encode((work / name).read_bytes()).decode()
lines = ["& {", "try {",
         f"$module = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b64('Recorder.bas')}'))",
         f"$expected = [Text.Encoding]::UTF8.GetString([Convert]::FromBase64String('{b64('expected.txt')}'))"]
lines.extend(Path("scripts/verify-recorder.ps1").read_text().splitlines())
lines.extend(["} catch { Write-Output ('FAILED ' + $_.Exception.Message); Write-Output $_.ScriptStackTrace; exit 1 }", "}", "", ""])
cmd = ["ssh", "-T", "-o", "BatchMode=yes", "-o", "StrictHostKeyChecking=yes",
       "-o", "ConnectTimeout=10", "--", sys.argv[1],
       "powershell.exe -NoLogo -NoProfile -NonInteractive -Command -"]
result = subprocess.run(cmd, input="\n".join(lines).encode(), stdout=subprocess.PIPE, timeout=300)
state = []
verdict = None
for line in result.stdout.decode(errors="replace").splitlines():
    if line.startswith("STATE "):
        state.append(line[6:])
        continue
    if line.startswith("RECORDER "):
        verdict = line
    print(line)
(work / "excel.txt").write_text("".join(f"{s}\n" for s in state))
if result.returncode or verdict is None or not verdict.startswith("RECORDER MATCH"):
    sys.exit("Excel did not reproduce the recorded state")
PY
