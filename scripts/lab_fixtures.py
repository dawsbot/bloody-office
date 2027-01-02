"""Fixture selection, batching and streaming shared by the formula lab runners.

verify-excel.sh and verify-libreoffice.sh both send the fixtures in
tests/formulas.txt (less tests/native-only.txt) to a spreadsheet application
in batches and stream its output back line by line.
"""
import base64
import os
from pathlib import Path
import subprocess
import sys
import threading


def encode(data):
    return base64.b64encode(data).decode('ascii')


def manifest():
    return Path('tests/formulas.txt').read_text().splitlines()


def select(names, env, target):
    """Drop native-only fixtures and keep only those named in env (a,b), if set."""
    native_only = set(Path('tests/native-only.txt').read_text().splitlines())
    only = [n for n in os.environ.get(env, '').split(',') if n]
    if only:
        names = [n for n in names if n in only]
    runnable = []
    for name in names:
        if name in native_only:
            print(f"{name}.tsv excluded from {target} comparison (native only)", flush=True)
            continue
        if not name.isidentifier():
            sys.exit("Invalid fixture name")
        runnable.append(name)
    return runnable


def batches(names, env, default=12):
    size = max(1, int(os.environ.get(env, str(default))))
    return [names[i:i + size] for i in range(0, len(names), size)]


def ssh_powershell(host):
    return ['ssh', '-T', '-o', 'BatchMode=yes', '-o', 'ConnectTimeout=10',
            '-o', 'StrictHostKeyChecking=yes', '--', host,
            'powershell.exe -NoLogo -NoProfile -NonInteractive -Command -']


def stream(cmd, payload, limit, on_line):
    """Run cmd with payload on stdin and pass each output line to on_line as it
    arrives. Returns (exit code, whether it ran past limit seconds)."""
    proc = subprocess.Popen(cmd, stdin=subprocess.PIPE, stdout=subprocess.PIPE)
    proc.stdin.write(payload)
    proc.stdin.close()
    # SIGTERM rather than SIGKILL so a local LibreOffice runner can close the
    # soffice it started.
    timer = threading.Timer(limit, proc.terminate)
    timer.start()
    for raw in proc.stdout:
        on_line(raw.decode(errors='replace').rstrip('\r\n'))
    proc.wait()
    timed_out = not timer.is_alive()
    timer.cancel()
    return proc.returncode, timed_out
