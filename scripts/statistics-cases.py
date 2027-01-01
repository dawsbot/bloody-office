"""Independent examples for Excel statistics using Python 3.10+."""
from pathlib import Path
from statistics import correlation, covariance, linear_regression, quantiles
from math import sqrt

cases = {}
def add(formula, result):
    assert formula not in cases
    cases[formula] = result

for fn in ('RANK','RANK.EQ','RANK.AVG'):
    for order in (0,1):
        for x in (1,2,3,4,5):
            values = sorted([2,3,1,4,2],reverse=not order)
            ranks = [i+1 for i,v in enumerate(values) if v==x]
            result = '#N/A' if not ranks else sum(ranks)/len(ranks) if fn=='RANK.AVG' else ranks[0]
            add(f'{fn}({x},D1:D5,{order})',result)
for suffix in ('','.INC','.EXC'):
    exclusive = suffix=='.EXC'
    values = [100,250,75,40,60]
    q = quantiles(values,n=4,method='exclusive' if exclusive else 'inclusive')
    edges = ['#NUM!','#NUM!'] if exclusive else [min(values),max(values)]
    for i,n in enumerate([edges[0],*q,edges[1]]):
        add(f'QUARTILE{suffix}(C1:C5,{i})',n)
        add(f'PERCENTILE{suffix}(C1:C5,{i/4})',n)
    for x in (0,10,25,35,40,50):
        value = ((x/10+1)/6 if exclusive else x/40) if x<=40 else '#N/A'
        add(f'PERCENTRANK{suffix}({{0,10,20,30,40}},{x},4)',int(value*10000)/10000 if x<=40 else value)
for x,y in [([1,2,3,4,5],[100,250,75,40,60]), ([2,4,7,13],[-3,-2,1,9]), ([1,2,3],[6,4,2])]:
    a,b = ('{'+','.join(map(str,v))+'}' for v in (y,x))
    fit = linear_regression(x,y)
    estimate = lambda v: fit.slope*v+fit.intercept
    r = correlation(x,y)
    c = covariance(x,y)
    for name, value in [('CORREL',r),('PEARSON',r),('RSQ',r*r),('SLOPE',fit.slope),
                        ('INTERCEPT',fit.intercept),('COVARIANCE.S',c),('COVARIANCE.P',c*(len(x)-1)/len(x)),
                        ('COVAR',c*(len(x)-1)/len(x)),('STEYX',sqrt(sum((estimate(i)-j)**2 for i,j in zip(x,y))/(len(x)-2)))]:
        add(f'{name}({a},{b})',value)
    for fn in ('FORECAST','FORECAST.LINEAR'):
        add(f'{fn}(9,{a},{b})',estimate(9))
for formula,result in [('AVERAGEIF(A1:A5,"East",C1:C5)',410/3),('AVERAGEIF(C1:C5,">=100")',175),
                       ('AVERAGEIF(A1:A5,"No match",C1:C5)','#DIV/0!'),
                       ('SLOPE({1,2},{5,5})','#DIV/0!'),('CORREL({1,2},{1,2,3})','#N/A')]:
    add(formula,result)
print(len(cases))
(Path(__file__).resolve().parents[1]/'tests/statistics.tsv').write_text(''.join(f'={k}\t{v}\n' for k,v in cases.items()))
