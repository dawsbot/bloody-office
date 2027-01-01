import sys
rows={"macos":[],"windows":[]}
for line in open("tests/shortcuts.tsv").read().splitlines()[1:]:
    f=line.split("\t")
    if f[3]=="" or f[5]=="missing": continue
    rows[f[0]].append(f[3]+"\t"+f[4])
def esc(t): return t.replace("\\","\\\\").replace('"','\\"').replace("$","$$").replace("\t","\\t")
out=["namespace sheets","","// Generated from tests/shortcuts.tsv (rows with a Sheets key that is not","// missing). The test in shortcut_table.blood keeps the two in step.","priv fn shortcut_specs(mac: bool) -> Vec<str> {","    if mac { return ["]
out+=['        "%s",'%esc(r) for r in rows["macos"]]
out+=["    ] }","    ["]
out+=['        "%s",'%esc(r) for r in rows["windows"]]
out+=["    ]","}",""]
open("src/shortcut_specs.blood","w").write("\n".join(out))
