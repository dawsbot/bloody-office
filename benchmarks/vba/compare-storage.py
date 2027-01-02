"""Summarize checked, alternating before/after runs and macOS sample profiles."""
import csv
import re
from pathlib import Path
from statistics import median

folder = Path(__file__).resolve().parent
build = folder.parents[1] / 'build'
cases = ['hot_loop', 'calls', 'arrays', 'strings', 'recursion', 'classes', 'dictionary', 'worksheet']
with (folder/'storage-timings.csv').open('w', newline='') as f:
    writer = csv.writer(f, lineterminator='\n')
    writer.writerow(['platform','case','version','batch','sample','ns'])
    for platform in ['mac','windows']:
        values = {}
        for batch, version in enumerate(['before','after','after','before'],1):
            data = (build/f'{platform}-{batch}.txt').read_text().splitlines()
            assert len(data) == 9*len(cases), (platform,batch,len(data))
            for case in cases:
                ns = [int(line.split()[1]) for line in data if line.startswith(case+' ')]
                assert len(ns)==9 and min(ns)>0, (case,ns)
                values.setdefault((case,version),[]).extend(ns)
                for i,n in enumerate(ns,1):
                    writer.writerow([platform,case,version,batch,i,n])
        print(platform)
        for case in cases:
            a,b = [median(values[case,v])/1e6 for v in ('before','after')]
            print(f'| {case} | {a:.3f} | {b:.3f} | {a/b:.2f}× |')
with (folder/'storage-cpu.csv').open('w', newline='') as f:
    writer = csv.writer(f, lineterminator='\n')
    writer.writerow(['case','version','symbol','top_of_stack_samples'])
    for case in ['dictionary','strings','arrays','hot_loop','calls']:
        for version in ['before','after']:
            text = (build/version/f'{case}.txt').read_text()
            rows = text.split('Sort by top of stack',1)[1].split('Binary Images:',1)[0]
            for symbol,count in re.findall(r'^\s*(\S+) +\(in [^)]+\) +(\d+)$',rows,re.M):
                symbol = re.sub(r'\$[0-9a-f]{24,}$','',symbol.removeprefix('blood$sheets_sheets.'))
                writer.writerow([case,version,symbol,count])
