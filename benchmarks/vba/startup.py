"""Measure parsing, compilation and in-session plan reuse outside the execution gate."""
import csv
import json
from pathlib import Path
import re
import shutil
from statistics import median
import subprocess
import tempfile

from gate import CASES, HERE, ROOT, run


def runner():
    template = (HERE / 'run.blood.in').read_text()
    prefix = template[:template.index('            let prog = vba_program')]
    prefix = re.sub(r'for name in \[.*?\]', 'for name in ' + json.dumps(CASES), prefix)
    return prefix + '''
            let cache = MacroPlanCache {}
            for pass_id in 0..32 {
                let start = std.perf.now_ns()
                let cold = vba_program(sources)
                let compiled = std.perf.now_ns()-start
                if vba_macro_proc(cold,"T").is_none() { return 1 }
                if pass_id==0 {
                    let first = macro_take_program(mut cache,sources)
                    cache.plan = .Some(move first)
                    continue
                }
                let warm = std.perf.now_ns()
                for _ in 0..256 {
                    let plan = macro_take_program(mut cache,sources)
                    cache.plan = .Some(move plan)
                }
                let reused = (std.perf.now_ns()-warm)/256
                let .Some(prog) = cache.plan else { return 1 }
                if vba_macro_proc(prog,"T").is_none() { return 1 }
                std.sys.Stdio.eprintln("$name $compiled $reused")
            }
        }
        0
    }
}
'''


def main():
    with tempfile.TemporaryDirectory() as directory:
        root = Path(directory)
        shutil.copytree(ROOT / 'src', root / 'src')
        for name in ('package.blood', 'package.lock'):
            shutil.copy(ROOT / name, root)
        path = root / 'src/main.blood'
        path.write_text(run('sed', '/^pub fn main()/,/^}/d', path) + '\n')
        (root / 'src/bench_entry.blood').write_text(runner())
        run('python3', HERE / 'prepare.py', '--extended', cwd=root)
        run('blood', 'build', '--release', '-o', root / 'bench', cwd=root)
        data = subprocess.run([root / 'bench'], cwd=root, text=True, stderr=subprocess.PIPE, check=True)
    rows = [line.split() for line in data.stderr.splitlines()]
    if [row[0] for row in rows] != [case for case in CASES for _ in range(31)]:
        raise ValueError('Incomplete measurements')
    output = ROOT / 'build/vba-startup.csv'
    output.parent.mkdir(exist_ok=True)
    with output.open('w') as f:
        writer = csv.writer(f, lineterminator='\n')
        writer.writerow(['case', 'compile_ns', 'reuse_ns'])
        writer.writerows(rows)
    for case in CASES:
        cold, warm = [median(int(row[i]) for row in rows if row[0] == case) for i in [1, 2]]
        print(f'{case:12} {cold:8} ns cold  {warm:5} ns cached')


if __name__ == '__main__':
    main()
