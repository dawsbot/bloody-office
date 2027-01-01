"""Cross-check the formula dispatcher and fixture calls against Microsoft's index."""
from collections import Counter
from pathlib import Path
import re
from urllib.request import urlopen

root = Path(__file__).resolve().parents[1]
url = 'https://support.microsoft.com/en-us/excel/excel-functions-alphabetical'
html = urlopen(url,timeout=30).read().decode()
catalog = set()
for row in re.findall(r'<tr\b.*?</tr>',html,re.S):
    if '<td' not in row:
        continue
    names = re.sub('<[^>]+>','',row.split('</td>')[0]).strip().split('  (')[0]
    catalog.update(names.replace("BETA.INVn","BETA.INV").split(", "))
if len(catalog)<500:
    raise ValueError("Check the Microsoft index layout")
source = (root/"src/functions.blood").read_text().split("priv fn aggregate")[0]
source += (root/"src/math_functions.blood").read_text().split("priv fn math_arity")[1].split("priv fn math_cell")[0]
source += (root/"src/finance_arrays.blood").read_text().split("priv fn financial_group")[1].split("priv fn finance_series")[0]
source += (root/"src/distribution_arrays.blood").read_text().split("priv fn distribution_group")[1].split("priv fn distribution_cell")[0]
implemented = set(re.findall(r'"([A-Z][A-Z0-9.]*)"',source))
hints = (root/"src/editing.blood").read_text().split("priv fn function_names()")[1].split('"')[1].split()
if implemented!=set(hints):
    raise ValueError(f"Completion mismatch {implemented.symmetric_difference(hints)}")
# Dot methods have a distinct parser and are not standalone functions.
methods = {n[1:-2].upper(): n for n in catalog if n.startswith(".") and n.endswith("()")}
dispatch = (root/"src/entity_methods.blood").read_text().split("priv fn entity_method(")[0]
implemented.update(methods[k] for k in dispatch.split(chr(34))[1].split())
native_only = set((root/"tests/native-only.txt").read_text().splitlines())
fixtures = (root/"tests/formulas.txt").read_text().splitlines()
if native_only - set(fixtures):
    raise ValueError("Unknown native fixture")
cases = Counter()
desktop = Counter()
standalone = Counter()
compared = 0
formulas = set()
for fixture in (root/"tests/formulas.txt").read_text().splitlines():
    for line in (root/f"tests/{fixture}.tsv").read_text().splitlines():
        formula = line.split("\t")[0]
        if formula in formulas:
            raise ValueError(f"Duplicate {formula}")
        formulas.add(formula)
        text = re.sub(r'"[^"]*"','',formula)
        calls = set(re.findall(r'(?<![\w.])([A-Z][A-Z0-9.]*)\(',text))
        calls.update(methods[k] for k in re.findall(r'\.([A-Z]+)\(',text.upper()) if k in methods)
        cases.update(calls)
        if fixture not in native_only:
            desktop.update(calls)
            compared += 1
            # Count only unwrapped calls with no nested expressions, no
            # alternate Excel result and a non-error expected value.
            parts = line.split("\t")
            single = re.fullmatch(r"=([A-Z][A-Z0-9.]*)\([^()]*\)", text)
            if single and len(parts) == 2 and parts[1] and not parts[1].startswith("#"):
                standalone[single[1]] += 1
print(len(catalog), len(implemented), len(cases), len(formulas), implemented-catalog, cases.keys()-implemented)
if cases.keys()-implemented or implemented-catalog:
    raise ValueError("Unknown fixture or catalog entries")
if implemented-set(cases):
    raise ValueError(f"Missing fixture calls: {implemented-set(cases)}")
out = ["# Excel function coverage","",
       f"[Microsoft alphabetical index]({url}) covers {len(catalog)} entries including aliases and entity methods. Sheets recognizes {len(implemented)} entries. {len(cases)} appear in {len(formulas):,} native formula cases. Of these, {len(desktop)} entries appear in {compared:,} formulas in the Windows Excel comparison suite.",
       "", f"**{len(standalone)} entries** have at least one standalone Excel comparison with a shared, non-error expected value. This stricter count requires exactly one function call with no other parentheses outside quoted strings. It excludes rows with different expected results for Excel and Sheets.",
       "", "The native and Excel case counts include nested calls. A passing example verifies its final result. It does not establish support for every argument, error, branch or Excel version. SUBTOTAL supports codes 1 through 11 and 101 through 111 for direct ranges.",
       "", "Regenerate with `python3 scripts/audit-functions.py`.", "",
       "| Function | Dispatcher | Native cases | Excel cases | Standalone value cases |","|---|---|---:|---:|---:|"]
for name in sorted(catalog|implemented):
    status = "Implemented" if name in implemented else "Missing"
    out.append(f"| `{name}` | {status} | {cases[name]} | {desktop[name]} | {standalone[name]} |")
(root/"tests/functions.md").write_text("\n".join(out)+"\n")
