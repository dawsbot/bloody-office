"""Run using LibreOffice's python.exe with a private, temporary profile."""
import os, pathlib, subprocess, sys, tempfile, time, uuid
import uno
from com.sun.star.beans import PropertyValue

def prop(key, val):
    return PropertyValue(key, 0, val, 0)

def source(file):
    lines = [s for s in file.read_text().split('Option Explicit',1)[1].splitlines() if not s.startswith('Attribute ')]
    header = 'Option VBASupport 1\n'
    if file.suffix == '.cls':
        header += 'Option ClassModule\n'
    return header + 'Option Explicit\n' + '\n'.join(lines)

def run(desktop, folder):
    doc = desktop.loadComponentFromURL('private:factory/scalc', '_blank', 0, (prop('Hidden', True),))
    try:
        libs = doc.BasicLibraries
        if not libs.hasByName('Standard'):
            libs.createLibrary('Standard')
        lib = libs.getByName('Standard')
        for file in folder.iterdir():
            if file.suffix in ('.bas', '.cls'):
                lib.insertByName(file.stem, source(file))
        script = doc.getScriptProvider().getScript('vnd.sun.star.script:Standard.Work.T?language=Basic&location=document')
        expected = int((folder/'expected.txt').read_text())
        for i in range(11):
            start = time.perf_counter_ns()
            result = script.invoke((), (), ())[0]
            elapsed = time.perf_counter_ns() - start
            if result != expected:
                raise ValueError(f'wrong result {result}')
            if i >= 2:
                print(folder.name, elapsed/1e6, flush=True)
    finally:
        doc.close(True)

with tempfile.TemporaryDirectory() as profile:
    pipe = 'pipe,name=vba' + uuid.uuid4().hex
    exe = pathlib.Path(sys.executable).parent / 'soffice.exe'
    proc = subprocess.Popen([str(exe), '-env:UserInstallation='+pathlib.Path(profile).as_uri(),
        '--headless','--norestore','--nofirststartwizard','--accept='+pipe+';urp;'])
    ctx = uno.getComponentContext()
    resolver = ctx.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver',ctx)
    for _ in range(100):
        try:
            remote = resolver.resolve('uno:'+pipe+';urp;StarOffice.ComponentContext')
            break
        except Exception:
            time.sleep(.2)
    desktop = remote.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop',remote)
    try:
        for f in sorted(pathlib.Path('cases').iterdir()):
            try:
                run(desktop,f)
            except Exception as e:
                print(f.name, 'failed',str(e)[:130],flush=True)
    finally:
        desktop.terminate()
        proc.wait(timeout=30)
