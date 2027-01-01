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
implemented = set(re.findall(r'"([A-Z][A-Z0-9.]*)"',source))
hints = (root/"src/editing.blood").read_text().split("priv fn function_names()")[1].split('"')[1].split()
if implemented!=set(hints):
    raise ValueError(f"Completion mismatch {implemented.symmetric_difference(hints)}")
cases = Counter()
formulas = set()
for fixture in (root/"tests/formulas.txt").read_text().splitlines():
    for line in (root/f"tests/{fixture}.tsv").read_text().splitlines():
        formula = line.split("\t")[0]
        if formula in formulas:
            raise ValueError(f"Duplicate {formula}")
        formulas.add(formula)
        cases.update(set(re.findall(r'\b([A-Z][A-Z0-9.]*)\(',re.sub(r'"[^"]*"','',formula))))
print(len(catalog), len(implemented), len(cases), len(formulas), implemented-catalog, cases.keys()-implemented)
if implemented-set(cases):
    raise ValueError(f"Missing fixture calls: {implemented-set(cases)}")
out = ["# Excel function coverage","",
       f"[Microsoft alphabetical index]({url}) covers {len(catalog)} entries including aliases and entity methods. The dispatcher recognizes {len(implemented)} functions. {len(cases)} appear in the {len(formulas):,} formula fixtures.",
       "", "Counts include nested calls. A passing example verifies its final result. It does not establish support for every argument, error, branch or Excel version. SUBTOTAL supports codes 1 through 11 and 101 through 111 for direct ranges.",
       "", "Regenerate with `python3 scripts/audit-functions.py`.", "",
       "| Function | Dispatcher | Fixture formulas |","|---|---|---:|"]
for name in sorted(catalog|implemented):
    status = "Implemented" if name in implemented else "Missing"
    out.append(f"| `{name}` | {status} | {cases[name]} |")
(root/"tests/functions.md").write_text("\n".join(out)+"\n")
