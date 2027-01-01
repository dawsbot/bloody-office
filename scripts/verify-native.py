"""Run the complete local fixture set against a staged Windows executable."""
import base64
import hashlib
import io
from pathlib import Path
import re
import subprocess
import sys
import zipfile

root = Path(__file__).resolve().parents[1]
host, candidate = sys.argv[1:]
if not re.fullmatch(r'[A-Za-z0-9_-]+\.exe', candidate):
    sys.exit("Pass the filename staged under BloodyOfficeBench")
digest = hashlib.sha256((root/'dist/Sheets.exe').read_bytes()).hexdigest()
payload = io.BytesIO()
with zipfile.ZipFile(payload,'w',compression=zipfile.ZIP_DEFLATED) as z:
    manifest = root/'tests/formulas.txt'
    z.write(manifest,'tests/formulas.txt')
    checks = []
    for name in manifest.read_text().splitlines():
        if not name.isidentifier():
            sys.exit("Invalid fixture name")
        fixture = root/f'tests/{name}.tsv'
        n = len(fixture.read_text().splitlines())
        checks.append(f'tests/{name}.tsv matches {n}/{n}')
        z.write(fixture,f'tests/{name}.tsv')
command = r"""& {
$ErrorActionPreference = 'Stop'
$dir = Join-Path $env:TEMP ([guid]::NewGuid().ToString())
try {
    $app = Join-Path $HOME 'BloodyOfficeBench\@CANDIDATE@'
    if ((Get-FileHash -LiteralPath $app).Hash -ne '@DIGEST@') { throw 'Wrong build' }
    [void][IO.Directory]::CreateDirectory($dir)
    $zip = Join-Path $dir 'fixtures.zip'
    [IO.File]::WriteAllBytes($zip,[Convert]::FromBase64String('@DATA@'))
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    [IO.Compression.ZipFile]::ExtractToDirectory($zip,$dir)
    $log = Join-Path $dir 'run.log'
    $p = Start-Process $app -ArgumentList '--verify-formulas' -PassThru -WorkingDirectory $dir -RedirectStandardError $log
    $handle = $p.Handle
    if (!$p.WaitForExit(120000)) { $p.Kill(); throw 'Fixture verification timed out' }
    $p.WaitForExit()
    Get-Content $log
    if ($p.ExitCode -ne 0) { throw "Windows fixture check failed $($p.ExitCode)" }
    Write-Output 'Native Windows formula verification complete'
} catch {
    Write-Output $_.Exception.Message
    exit 1
} finally {
    if (Test-Path -LiteralPath $dir) { Remove-Item -LiteralPath $dir -Force -Recurse }
}
}

"""
command = command.replace('@CANDIDATE@',candidate).replace('@DIGEST@',digest)
command = command.replace('@DATA@',base64.b64encode(payload.getvalue()).decode())
result = subprocess.run(['ssh','-T','-o','BatchMode=yes','-o','ConnectTimeout=10','--',host,
                         'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -'],
                        input=command.encode(),stdout=subprocess.PIPE,timeout=180)
print(result.stdout.decode(errors='replace'))
if result.returncode or b'Native Windows formula verification complete' not in result.stdout or any(
        line.encode() not in result.stdout.splitlines() for line in checks):
    sys.exit('Native Windows verification failed')
