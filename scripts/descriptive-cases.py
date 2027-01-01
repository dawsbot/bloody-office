"""Independent reference examples for Excel descriptive statistics."""
from statistics import mean, variance, pvariance, stdev, pstdev, geometric_mean, harmonic_mean
from pathlib import Path

cases = {}
for data in ([2,1,2,5,9],[1,2,3,4],[100,250,75,40,60],[100,100,90,1,5,4]):
    x = ','.join(map(str,data))
    n = len(data)
    center = mean(data)
    z = [(v-center)/stdev(data) for v in data]
    skew = n*sum(v**3 for v in z)/((n-1)*(n-2))
    kurt = n*(n+1)*sum(v**4 for v in z)/((n-1)*(n-2)*(n-3))-3*(n-1)**2/((n-2)*(n-3))
    for name,v in (('AVERAGEA',center),('MINA',min(data)),('MAXA',max(data)),('VARA',variance(data)),
                   ('VARPA',pvariance(data)),('STDEVA',stdev(data)),('STDEVPA',pstdev(data)),
                   ('AVEDEV',mean(abs(v-center) for v in data)),('DEVSQ',sum((v-center)**2 for v in data)),
                   ('GEOMEAN',geometric_mean(data)),('HARMEAN',harmonic_mean(data)),('SKEW',skew),
                   ('SKEW.P',mean(((v-center)/pstdev(data))**3 for v in data)),('KURT',kurt)):
        cases[f'{name}({x})'] = v
    cases[f'TRIMMEAN({{{x}}},0.5)'] = mean(sorted(data)[1:-1])
for name,op in (('AVERAGEA',mean),('MINA',min),('MAXA',max),('VARA',variance),('VARPA',pvariance),
                ('STDEVA',stdev),('STDEVPA',pstdev)):
    cases[f'{name}(A1:C5)'] = op([0]*10+[100,250,75,40,60])
    cases[f'{name}(TRUE(),FALSE(),"3",4)'] = op([1,0,3,4])
for name in ('MODE','MODE.SNGL'):
    cases[f'{name}(D1:D5)'] = 2
    cases[f'{name}(C1:C5)'] = '#N/A'
for fn in ('VARA','STDEVA','SKEW','KURT'):
    cases[f'{fn}(1)'] = '#DIV/0!'
for fn in ('GEOMEAN','HARMEAN'):
    cases[f'{fn}(1,0,3)'] = '#NUM!'
cases['INDEX(MODE.MULT({1,2,2,1,3}),2)'] = 2
cases['SUM(MODE.MULT({1,2,2,1,3}))'] = 3
cases['TRIMMEAN(C1:C5,1)'] = '#NUM!'
for i,v in enumerate([1,2,1,1],1):
    cases[f'INDEX(FREQUENCY(C1:C5,{{50,75,200}}),{i})'] = v
print(len(cases))
(Path(__file__).resolve().parents[1]/'tests/descriptive.tsv').write_text(''.join(f'={k}\t{v}\n' for k,v in cases.items()))
