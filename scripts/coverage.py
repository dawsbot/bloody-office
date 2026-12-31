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
(tests/"coverage.tsv").write_text("".join(f"{f}\t{v}\n" for f,v in cases.items()))
