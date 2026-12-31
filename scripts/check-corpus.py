"""Check local files offline or send edited public samples to the configured Excel lab."""
import os
from pathlib import Path
import subprocess
import sys
import tempfile
import zipfile

def verify(source, out):
    env = dict(os.environ, SHEETS_CORPUS_INPUT=str(source), SHEETS_CORPUS_OUTPUT=str(out),
               BLOOD_NO_VERDICT_CACHE="1", BLOOD_TEST_TIMEOUT_MS="180000")
    subprocess.run(["blood","test","-k","external XLSX preservation"], env=env,
                   cwd=Path(__file__).resolve().parents[1], check=True,timeout=210)
    changed = {"xl/workbook.xml","xl/_rels/workbook.xml.rels","[Content_Types].xml"}
    with zipfile.ZipFile(source) as original, zipfile.ZipFile(out) as saved:
        for part in original.namelist():
            if part not in changed and original.read(part)!=saved.read(part):
                raise ValueError(f"unexpected change to {part}")

def excel_check(samples):
    # Only the known public samples can be transferred by this runner.
    import uuid
    host = os.environ.get("EXCEL_SSH_HOST") or subprocess.check_output(
        ["git","config","sheets.excelHost"],text=True).strip()
    flags = ["-o","BatchMode=yes","-o","StrictHostKeyChecking=yes","-o","ConnectTimeout=10"]
    ssh = ["ssh","-T",*flags,"--",host,"powershell.exe -NoProfile -NonInteractive -Command -"]
    files = []
    try:
        for sample in samples:
            name = f"Sheets-test-{uuid.uuid4().hex}.xlsx"
            files.append(name)
            subprocess.run(["scp",*flags,"--",str(sample),host+":"+name],check=True,timeout=180)
        source = Path(__file__).with_name("verify-samples.ps1").read_text()
        command = "& {\n$files = @(" + ",".join(map(repr,files)) + ")\n" + source + "\n}\n\n"
        run = subprocess.run(ssh,input=command.encode(),stdout=subprocess.PIPE,timeout=540,check=True)
        output = run.stdout.decode(errors="replace").replace("\r","")
        passed = set()
        for line in output.splitlines():
            if line.startswith("PASS "):
                passed.add(line.split()[1])
            for name, sample in zip(files,samples):
                line = line.replace(name,sample.name)
            print(line,flush=True)
        if passed != set(files):
            raise ValueError("Desktop Excel sample verification incomplete")
    finally:
        cleanup = "".join(f"[IO.File]::Delete((Join-Path $HOME '{f}'))\n"
                          for name in files for f in (name,name+".saved.xlsx"))
        cleanup = "& {\n$ErrorActionPreference='Stop'\ntry {\n"+cleanup+"} catch { Write-Error $_; exit 1 }\n}\n\n"
        subprocess.run(ssh,input=cleanup.encode(),timeout=30,check=True)

def run_suite(tmp):
    import hashlib
    from urllib.request import urlopen
    public = sys.argv[1] == "--samples"
    if public:
        files = []
        for row in (Path(__file__).resolve().parents[1]/"tests/corpus.tsv").read_text().splitlines():
            digest,name,url = row.split("\t")
            path = tmp/name
            raw = urlopen(url,timeout=90).read()
            if hashlib.sha256(raw).hexdigest()!=digest:
                raise ValueError(f"Sample changed: {name}")
            path.write_bytes(raw)
            files.append(path)
    else:
        files = [f.resolve() for f in Path(sys.argv[1]).iterdir()
                 if f.suffix.lower()==".xlsx" and not f.name.startswith("~$")]
    if not files:
        sys.exit("No XLSX files")
    errors = []
    outputs = []
    for source in sorted(files):
        print(source.name, flush=True)
        try:
            out = tmp/("edited-"+source.name)
            verify(source,out)
            outputs.append(out)
        except Exception as exc:
            print(exc, flush=True)
            errors.append(source.name)
    print(f"{len(outputs)}/{len(files)} passed. Failures {errors}",flush=True)
    if public and "--excel" in sys.argv and outputs:
        excel_check(outputs)
    sys.exit(bool(errors))

if __name__=="__main__":
    with tempfile.TemporaryDirectory() as tmp:
        run_suite(Path(tmp))
