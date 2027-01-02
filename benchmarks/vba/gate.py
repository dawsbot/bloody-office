"""Run checked release benchmarks in balanced pairs on macOS and the Windows lab."""
import argparse
import csv
import json
import os
from pathlib import Path
import re
import shutil
from statistics import median
import subprocess
import tempfile
import uuid

from extended import CASES as EXTRA

HERE = Path(__file__).resolve().parent
ROOT = HERE.parents[1]
CASES = 'hot_loop calls arrays strings recursion classes dictionary worksheet'.split() + list(EXTRA)
ORDER = 'ABBA' * 2
LIMIT = 1.02


def run(*cmd, cwd=ROOT):
    return subprocess.run(cmd, cwd=cwd, check=True, stdout=subprocess.PIPE, text=True).stdout.strip()


def latest():
    tags = run('git', 'tag', '--sort=-version:refname').splitlines()
    for tag in tags:
        if re.fullmatch(r'v[0-9]+\.[0-9]+\.[0-9]+', tag):
            return tag
    raise SystemExit('No stable release tag available. Fetch release tags first.')


def build(folder, tag, platforms):
    folder.mkdir()
    if tag:
        archive = folder / 'release.tar'
        run('git', 'archive', '-o', archive, tag, 'src', 'package.blood', 'package.lock')
        run('tar', 'xf', archive, cwd=folder)
    else:
        shutil.copytree(ROOT / 'src', folder / 'src')
        for file in ('package.blood', 'package.lock'):
            shutil.copy(ROOT / file, folder)
    runner = (HERE / 'run.blood.in').read_text()
    runner, replacements = re.subn(r'for name in \[.*?\]', 'for name in ' + json.dumps(CASES), runner)
    if replacements != 1:
        raise ValueError('Runner workload list missing')
    # Compile identical runners and use the same toolchain on both sides.
    if 'windows' in platforms:
        tools = Path(os.environ.get('SHEETS_TOOLS', ROOT / '.tools')).resolve()
        (folder / '.tools').symlink_to(tools)
        (folder / 'scripts').mkdir()
        shutil.copy(ROOT / 'scripts/windows.sh', folder / 'scripts')
        harness = folder / 'benchmarks/vba'
        harness.mkdir(parents=True)
        shutil.copy(HERE / 'build-sheets.sh', harness)
        (harness / 'run.blood.in').write_text(runner)
        run('sh', 'benchmarks/vba/build-sheets.sh', cwd=folder)
    if 'mac' in platforms:
        main = folder / 'src/main.blood'
        main.write_text(run('sed', '/^pub fn main()/,/^}/d', main) + '\n')
        (folder / 'src/bench_entry.blood').write_text(runner)
        run('blood', 'build', '--release', '--symbols', '-o', folder / 'bench', cwd=folder)


def measure(platform, binaries, cases):
    if platform == 'mac':
        return [subprocess.run([binaries[k]], cwd=cases, check=True, stderr=subprocess.PIPE,
                               text=True).stderr for k in ORDER]
    host = os.getenv('EXCEL_SSH_HOST') or run('git', 'config', 'sheets.excelHost')
    remote = 'vba-gate-' + uuid.uuid4().hex
    run('ssh', '-T', host, f'New-Item -ItemType Directory {remote} | Out-Null')
    try:
        run('scp', '-qr', cases / 'cases', f'{host}:{remote}/')
        for k, binary in binaries.items():
            run('scp', '-q', binary, f'{host}:{remote}/{k}.exe')
        data = run('ssh', '-T', host, f'''cd {remote}
foreach ($k in "{ORDER}".ToCharArray()) {{
    cmd /c "$k.exe 2> timings.txt"
    if ($LASTEXITCODE) {{ throw "Runner failed" }}
    Get-Content timings.txt
    echo END
}}''')
        chunks = data.split('END')
        if chunks.pop().strip():
            raise ValueError('Unexpected output from lab')
        return chunks
    finally:
        run('ssh', '-T', host, f'Remove-Item -LiteralPath {remote} -Recurse -Force')


def report(platform, batches, writer):
    if len(batches) != len(ORDER):
        raise ValueError('Incomplete run')
    samples = {case: [] for case in CASES}
    for i, data in enumerate(batches):
        rows = [line.split() for line in data.strip().splitlines()]
        if [row[0] for row in rows] != [case for case in CASES for _ in range(9)]:
            raise ValueError(f'Invalid or incomplete results in batch {i+1}: {rows[:3]}')
        for case in CASES:
            times = [int(ns) for name, ns in rows if name == case]
            if min(times) <= 0:
                raise ValueError('Invalid time')
            for ns in times:
                writer.writerow([platform, case, i+1, ORDER[i], ns])
            samples[case].append(median(times))
    failures = []
    for case, values in samples.items():
        a, b = [[v for k, v in zip(ORDER, values) if k == side] for side in 'AB']
        ratio = median([y / x for x, y in zip(a, b)])
        print(f'{platform:7} {case:12} {median(a)/1e6:10.6f} -> {median(b)/1e6:10.6f} ms  {ratio-1:+.2%}')
        if ratio > LIMIT:
            failures.append(f'{platform}/{case}')
    return failures


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument('platform', choices=['mac', 'windows', 'all'], default='all', nargs='?')
    parser.add_argument('--baseline')
    args = parser.parse_args()
    tag = args.baseline or latest()
    platforms = ['mac', 'windows'] if args.platform == 'all' else [args.platform]
    print('VBA baseline', tag, run('git', 'rev-parse', tag + '^{commit}'), flush=True)
    output = ROOT / 'build/vba-gate.csv'
    output.parent.mkdir(exist_ok=True)
    failures = []
    with tempfile.TemporaryDirectory() as tmp, output.open('w', newline='') as f:
        root = Path(tmp)
        run('python3', HERE / 'prepare.py', '--extended', cwd=root)
        writer = csv.writer(f, lineterminator='\n')
        writer.writerow(['platform', 'case', 'batch', 'version', 'ns'])
        for side in 'AB':
            build(root / side, tag if side == 'A' else None, platforms)
        for platform in platforms:
            path = 'bench' if platform == 'mac' else 'build/Bench.exe'
            batches = measure(platform, {k: root / k / path for k in 'AB'}, root)
            failures.extend(report(platform, batches, writer))
    if failures:
        raise SystemExit('VBA regression over 2% in ' + ', '.join(failures))


if __name__ == '__main__':
    main()
