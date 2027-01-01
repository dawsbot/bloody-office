"""Generate deterministic scalar checks using Python's independent calculations."""
from pathlib import Path
from random import Random
from statistics import median
from datetime import date
from math import prod, trunc, floor

root = Path(__file__).resolve().parents[1]
tests = root / "tests"
seen = {line.split("\t")[0] for name in ("excel","independent")
        for line in (tests / (name+".tsv")).read_text().splitlines()}
rng = Random(38724)
cases = {}
while len(cases) < 4500:
    a,b,c,d = [rng.randint(-99,99) for _ in range(4)]
    b = b or 1
    nums = [a,b,c,d]
    s = ",".join(map(str,nums))
    y,m,day = rng.randint(1901,2099),rng.randint(1,12),rng.randint(1,28)
    text = "".join(rng.choices("AbcDEfgHijk",k=10))
    k = rng.randint(1,4)
    for formula,expected in [
        (f"SUM({s})",sum(nums)),(f"MEDIAN({s})",median(nums)),
        (f"AVERAGE({s})",sum(nums)/4),(f"PRODUCT({s})",prod(nums)),
        (f"MIN({s})",min(nums)),(f"MAX({s})",max(nums)),
        (f"SUMSQ({s})",sum(x*x for x in nums)),
        (f"MOD({a},{b})",a%b),(f"QUOTIENT({a},{b})",trunc(a/b)),
        (f"POWER({a},{k})",a**k),(f"INT({a}/{b})",floor(a/b)),
        (f"ROUNDUP({a}/10,0)",trunc(a/10)+(0 if a%10==0 else (1 if a>0 else -1))),
        (f"ROUNDDOWN({a}/{b},0)",trunc(a/b)),
        (f"IF(AND({a}<{b},{c}<>{d}),{a},{d})",a if a<b and c!=d else d),
        (f"IFERROR({a}/({b}-{c}),{d})",a/(b-c) if b!=c else d),
        (f"IF(OR({a}={b},{c}>{d}),{b},{c})",b if a==b or c>d else c),
        (f"DATE({y},{m},{day})",(date(y,m,day)-date(1899,12,30)).days),
        (f'LOWER(LEFT("{text}",{k}))',text[:k].lower()),
        (f'UPPER(RIGHT("{text}",{k}))',text[-k:].upper()),
        (f'MID("{text}",{k},4)',text[k-1:k+3]),
        (f"INDEX({{{s}}},1,{k})",nums[k-1]),
        (f"LARGE({{{s}}},{k})",sorted(nums,reverse=True)[k-1]),
        (f"SUM(SEQUENCE({k},2,{a},{b}))",sum(a+i*b for i in range(2*k))),
        (f"LET(cost,{a},tax,{b},cost*tax+{c})",a*b+c),
        (f'COUNTIF(C1:C5,">{a}")',sum(x>a for x in [100,250,75,40,60])),
        (f'SUMIF(C1:C5,"<={a}",D1:D5)',sum(v for x,v in zip([100,250,75,40,60],[2,3,1,4,2]) if x<=a)),
    ]:
        if "="+formula not in seen:
            cases["="+formula] = expected
        if len(cases)==4500:
            break
# Exercise the type predicates with matching and nonmatching operands.
for i in range(1, 13):
    word = f"East{i}"
    n = i % 4 + 1
    items = [i, 2-i, 42, -i]
    array = "{" + ",".join(map(str, items)) + "}"
    for formula, expected in [
        (f'IF(ISNUMBER({i}),1,0)', 1),
        (f'IF(ISTEXT("{i}"),1,0)', 1),
        (f'IF(ISNONTEXT("{word}"),1,0)', 0),
        (f'IF(ISLOGICAL({i}>3),1,0)', 1),
        (f'IF(ISBLANK(C{i}),1,0)', int(i > 5)),
        (f'IF(ISNA(IF({i}>6,NA(),1)),1,0)', int(i > 6)),
        (f'IF(ISERROR(1/({i}-4)),1,0)', int(i == 4)),
        (f'IF(ISERR(IF({i}>6,NA(),1/0)),1,0)', int(i <= 6)),
        (f'IF(NOT({i}<6),1,0)', int(i >= 6)),
        (f'IF(TRUE(),{i},0)', i),
        (f'IF(FALSE(),1,{i})', i),
        (f'IFNA(NA(),{i}+1)', i+1),
        (f'COUNTBLANK(A1:A{i})', max(0, i-5)),
        (f'SMALL({array},{n})', sorted(items)[n-1]),
        (f'IF(EXACT("{word}","{word.lower()}"),1,0)', 0),
        (f'TRIM("   {word}    sales  ")', f"{word} sales"),
        (f'CLEAN("{word}")', word),
        (f'SUBSTITUTE("{word}-East","East","West",2)', f"{word}-West"),
        (f'REPT("ab",{i})', "ab"*i),
        (f'TEXTJOIN("|",TRUE,"{word}","","end")', f"{word}|end"),
    ]:
        assert "="+formula not in cases and "="+formula not in seen
        cases["="+formula] = expected
# Slice plain Python lists independently of the spreadsheet evaluator.
for i in range(100):
    start = i - 50
    grid = [[start + r*4 + c for c in range(4)] for r in range(5)]
    source = f"SEQUENCE(5,4,{start})"
    a = 1+i%4
    b = 1+i%3
    rows = a if i%2 else -a
    cols = b if i%5 else -b
    take = grid[:a] if rows>0 else grid[-a:]
    drop = grid[a:] if rows>0 else grid[:-a]
    for formula, expected in [
        (f"SUM(TAKE({source},{rows},{cols}))", sum(sum(r[:b] if cols>0 else r[-b:]) for r in take)),
        (f"SUM(DROP({source},{rows},{cols}))", sum(sum(r[b:] if cols>0 else r[:-b]) for r in drop)),
        (f"SUM(CHOOSECOLS({source},{a},-1,{a}))", sum(2*r[a-1]+r[-1] for r in grid)),
        (f"SUM(CHOOSEROWS({source},-{a},1))", sum(grid[-a])+sum(grid[0])),
        (f"INDEX(TRANSPOSE({source}),{b},{a})", grid[a-1][b-1]),
    ]:
        assert "="+formula not in cases and "="+formula not in seen
        cases["="+formula] = expected
assert len(cases) == 5240
(tests/"coverage.tsv").write_text("".join(f"{f}\t{v}\n" for f,v in cases.items()))
