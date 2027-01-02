"""Validate the sample counts, strip host paths and report median milliseconds."""
import csv
import re
import statistics
from pathlib import Path

cases = ['hot_loop','calls','arrays','strings','recursion','classes','dictionary','worksheet']
engines = ['Sheets','Excel','RD-VBA','vba-ng','Calc']
results = {}
for engine, filename in [('Sheets','sheets'),('Excel','excel'),('vba-ng','ng'),('Calc','calc')]:
    lines = Path(f'samples/{filename}.txt').read_text(encoding='utf-8-sig').splitlines()
    for case in cases:
        values = [float(line.split()[1]) / (1e6 if engine == 'Sheets' else 1)
                  for line in lines if re.fullmatch(case + r' [0-9.]+',line)]
        if case == 'worksheet' and engine == 'vba-ng':
            assert any('Cells' in line and 'failed' in line for line in lines)
            continue
        assert len(values) == 9 and min(values)>0, (engine,case,values)
        results[case,engine] = values
for case in cases:
    log = Path(f'samples/rd-{case}.txt').read_text(encoding='utf-8-sig')
    if case == 'worksheet':
        assert 'not defined: Cells' in log
        continue
    match = re.search(r'Work.BenchRun\s+9\s+([0-9.]+) ms\s+([0-9.]+) ms',log)
    assert match,case
    results[case,'RD-VBA'] = [float(match[2])]
with open('timings.csv','w',newline='') as out:
    w = csv.writer(out,lineterminator='\n')
    w.writerow(['workload','engine','median_ms'] + [f'run_{i+1}_ms' for i in range(9)])
    for case in cases:
        row = [case]
        for engine in engines:
            samples = results.get((case,engine), [])
            median = statistics.median(samples) if samples else None
            row.append(f'{median:.3f}' if median else 'N/A')
            w.writerow([case,engine,median] + (samples if len(samples)==9 else ['']*9))
        print('| ' + ' | '.join(row) + ' |')
