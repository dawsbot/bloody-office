"""Generate deterministic scalar checks using Python's independent calculations."""
from pathlib import Path
from random import Random
from statistics import median, mean, variance, pvariance, stdev, pstdev
from calendar import monthrange
from datetime import date
import math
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
for i in range(1, 51):
    x = (i-25)/25
    y = (i-23)/10
    j = i+1
    sign = -1 if y<0 else 1
    for formula, expected in [
        (f"PI()*{i}", math.pi*i),
        (f"SIN({x})", math.sin(x)), (f"COS({x})", math.cos(x)),
        (f"TAN({x})", math.tan(x)), (f"ASIN({x})", math.asin(x)),
        (f"ACOS({x})", math.acos(x)), (f"ATAN({y})", math.atan(y)),
        (f"ATAN2({x},{y})", math.atan2(y,x)),
        (f"SINH({y})", math.sinh(y)), (f"COSH({y})", math.cosh(y)),
        (f"TANH({y})", math.tanh(y)), (f"DEGREES({x})", math.degrees(x)),
        (f"RADIANS({i})", math.radians(i)), (f"EXP({y})", math.exp(y)),
        (f"LN({j})", math.log(j)), (f"LOG10({j})", math.log10(j)),
        (f"LOG({j},2)", math.log2(j)), (f"SQRTPI({i})", math.sqrt(math.pi*i)),
        (f"EVEN({y})", sign*2*math.ceil(abs(y)/2)),
        (f"ODD({y})", sign*(2*math.ceil((abs(y)-1)/2)+1)),
    ]:
        assert "="+formula not in cases and "="+formula not in seen
        cases["="+formula] = expected
for formula, expected in [
    ("COLUMNS(A1:D4)", 4), ('CONCAT(A1,":",B2)', "East:Closed"),
    ('CONCATENATE(A3,"-",B4)', "West-Open"), ('INDIRECT("C3")', 75),
    ('MINIFS(C1:C5,A1:A5,"East")', 60), ("SUM(OFFSET(C1,1,0,2,1))", 325),
    ("SUBTOTAL(109,C1:C5)", 525), ('TEXT(0.235,"0.0%")', "23.5%"),
    ("IF(AND(TODAY()>DATE(2020,1,1),INT(TODAY())=TODAY()),1,0)", 1),
    ('XMATCH("East",A1:A5,0,-1)', 5),
    ("ATAN2(0,0)", "#DIV/0!"), ("LOG(2,1)", "#DIV/0!"),
    ("LOG(1,-1)", "#NUM!"), ("ASIN(2)", "#NUM!"), ("ACOS(-2)", "#NUM!"),
    ("SQRTPI(-1)", "#NUM!"), ("LN(0)", "#NUM!"), ("LOG10(-1)", "#NUM!"),
    ("LOG(1000)", 3), ("ATAN2(-1,0)", math.pi),
]:
    assert "="+formula not in cases and "="+formula not in seen
    cases["="+formula] = expected
values = [100, 250, 75, 40, 60]
for code, operation in enumerate((mean, len, len, max, min, prod, stdev, pstdev, sum, variance, pvariance), 1):
    for mode in (code, code+100):
        formula = f"=SUBTOTAL({mode},C1:C4,C5)"
        assert formula not in cases and formula not in seen
        cases[formula] = operation(values)
# Civil dates and month-end clipping, computed with Python's calendar.
epoch = date(1899,12,30)
for serial, parts in [(0,(1900,1,0)), (1,(1900,1,1)), (59,(1900,2,28)), (60,(1900,2,29)), (61,(1900,3,1))]:
    for name, part in zip(("YEAR","MONTH","DAY"), parts):
        cases[f"={name}({serial})"] = part
for name in ("YEAR","MONTH","DAY","WEEKDAY"):
    cases[f"={name}(-1)"] = "#NUM!"
    cases[f"={name}(2958466)"] = "#NUM!"
for day in (date(1904,2,29),date(1999,12,31),date(2000,1,31),date(2023,1,31),
            date(2024,2,29),date(2024,3,31),date(2024,8,30),date(2100,2,28)):
    serial = (day-epoch).days
    for name, part in zip(("YEAR","MONTH","DAY"), (day.year,day.month,day.day)):
        cases[f"={name}({serial}.75)"] = part
    cases[f"=WEEKDAY({serial})"] = day.isoweekday()%7+1
    for mode in (1,2,3,11,12,13,14,15,16,17):
        start = {1:6,2:0,3:0}.get(mode,mode-11)
        cases[f"=WEEKDAY({serial},{mode})"] = (day.weekday()-start)%7 + (mode!=3)
    for offset in (-13,-1,0,1,2,12,24):
        y, m = divmod(day.year*12+day.month-1+offset,12)
        last = monthrange(y,m+1)[1]
        for name, d in (("EDATE",min(day.day,last)),("EOMONTH",last)):
            cases[f"={name}({serial},{offset})"] = (date(y,m+1,d)-epoch).days
for name in ("EDATE","EOMONTH"):
    for n, offset in ((-1,0),(1,-1),(2958465,1),(2958466,0)):
        cases[f"={name}({n},{offset})"] = "#NUM!"
for serial, months, shifted, end in ((0,0,0,31),(0,1,31,59),(31,1,59,59),(60,0,59,59),(60,1,89,91),
                                    (61,-1,32,59),(61,1.75,92,121)):
    cases[f"=EDATE({serial},{months})"] = shifted
    cases[f"=EOMONTH({serial},{months})"] = end
for mode in (0,4,18):
    cases[f"=WEEKDAY(61,{mode})"] = "#NUM!"
for h,m,s in [(0,0,0),(12,0,0),(23,59,59),(24,0,0),(36,0,5),(0,61,60),(1,-10,0),
              (0,1,-1),(0,0,-1),(0,-1,1),(-1,120,0),(32767,0,0),(0,32768,0),(1.9,2.9,3.9)]:
    seconds = trunc(h)*3600+trunc(m)*60+trunc(s)
    cases[f"=TIME({h},{m},{s})"] = "#NUM!" if seconds<0 or max(h,m,s)>32767 else seconds%86400/86400
for day in (0,1,60,45001,2958465):
    for second in (0,1,59,60,3599,3600,43200,86399,59.75,3599.75,86399.75):
        rounded = floor(second+0.5)%86400
        for name, v in zip(("HOUR","MINUTE","SECOND"), (rounded//3600,rounded//60%60,rounded%60)):
            cases[f"={name}({day}+{second}/86400)"] = "#NUM!" if day==2958465 and second>=86399.5 else v
for name in ("HOUR","MINUTE","SECOND"):
    for n in (-1,2958466):
        cases[f"={name}({n})"] = "#NUM!"
for h,m,s in [(0,0,0),(1,2,3),(12,0,0),(13,45,50),(23,59,59)]:
    for padded in (False,True):
        for precise in (False,True):
            for ampm in (False,True):
                mask = ("hh" if padded else "h")+":mm"+(":ss" if precise else "")+(" AM/PM" if ampm else "")
                minutes = h*60+m
                hr = minutes//60
                display = (hr-1)%12+1 if ampm else hr
                out = str(display).zfill(2 if padded else 1)+f":{minutes%60:02}"
                if precise:
                    out += f":{s:02}"
                if ampm:
                    out += " AM" if hr<12 else " PM"
                cases[f'=TEXT(TIME({h},{m},{s}),"{mask}")'] = out
for text,h,m,s in [
        ("00:00",0,0,0),("12:00 AM",0,0,0),("12:00 pm",12,0,0),("1:05 PM",13,5,0),
        ("1:02:03 am",1,2,3),("23:59:59",23,59,59),("7:08",7,8,0),("3 PM",15,0,0),
        ("  9:10 PM  ",21,10,0),(" 9:10 PM",21,10,0),("9:10 PM ",21,10,0),
        (" 13:05",13,5,0),("13:05 ",13,5,0),("24:00",0,0,0),("25:00",1,0,0),("1:70",2,10,0),
        ("2024-06-01 14:30:05",14,30,5),("9:12:05 PM",21,12,5)]:
    for name, v in (("TIMEVALUE",(h*3600+m*60+s)/86400),("HOUR",h),("MINUTE",m),("SECOND",s)):
        cases[f'={name}("{text}")'] = "#VALUE!" if name!="TIMEVALUE" and text!=text.lstrip() else v
for text in ("","invalid","0.25","13:00 PM","12:ab:00","-3:00"):
    cases[f'=TIMEVALUE("{text}")'] = "#VALUE!"
# Numeric samples, direct scalar coercion and references with non-numeric cells.
samples = [
    ("C1:C5",values), ("C1:C2,C3:C5",values), ("A1:C5",values),
    ("A1:A5",[]), ("C2", [250]), ("A1,C1,C2",[100,250]),
    ('"8",2,TRUE(),FALSE()',[8,2,1,0]), ('{4,6,8,10}',[4,6,8,10]),
    ('1000000001,1000000002,1000000003',[1000000001,1000000002,1000000003]),
    ("4,4,4,4",[4]*4), ("-1.25,0,1.25",[-1.25,0,1.25]),
]
for size in range(2,21):
    nums = [rng.randint(-100,100) for _ in range(size)]
    samples.append((",".join(map(str,nums)),nums))
for fn,op in (("VAR",variance),("VAR.S",variance),("VARP",pvariance),("VAR.P",pvariance),
              ("STDEV",stdev),("STDEV.S",stdev),("STDEVP",pstdev),("STDEV.P",pstdev)):
    for arg,data in samples:
        minimum = 1 if fn.endswith("P") else 2
        cases[f"={fn}({arg})"] = op(data) if len(data)>=minimum else "#DIV/0!"
    cases[f'={fn}("invalid",2)'] = "#VALUE!"
    cases[f'={fn}(1/0,2)'] = "#DIV/0!"
assert len(cases) == 7113
(tests/"coverage.tsv").write_text("".join(f"{f}\t{v}\n" for f,v in cases.items()))
