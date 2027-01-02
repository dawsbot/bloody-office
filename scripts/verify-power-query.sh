#!/bin/sh
# Has desktop Excel open tests/power_query/sales.xlsx, read its three
# queries, refresh them and compare with the cached tables, then refresh
# again after an edit to prove the queries ran. See tests/README.md.
set -eu
cd "$(dirname "$0")/.."
host=${EXCEL_SSH_HOST:-$(git config --get sheets.excelHost || true)}
if [ -z "$host" ]; then
    echo 'Configure the Windows lab with git config --local sheets.excelHost user@host' >&2
    exit 1
fi
python3 - "$host" <<'PY'
import base64, subprocess, sys
from pathlib import Path
payload = base64.b64encode(Path("tests/power_query/sales.xlsx").read_bytes()).decode()
lines = ["& {", "try {", f"$payload = '{payload}'"]
lines.extend(Path("scripts/verify-power-query.ps1").read_text().splitlines())
lines.extend(["} catch { Write-Output $_.Exception.Message; exit 1 }", "}", "", ""])
cmd = ["ssh", "-T", "-o", "BatchMode=yes", "-o", "StrictHostKeyChecking=yes", "-o", "ConnectTimeout=10", "--",
       sys.argv[1], "powershell.exe -NoLogo -NoProfile -NonInteractive -Command -"]
result = subprocess.run(cmd, input="\n".join(lines).encode(), timeout=600)
sys.exit(result.returncode)
PY
