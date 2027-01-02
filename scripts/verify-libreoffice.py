"""Evaluate the Excel-verified formula fixtures in LibreOffice Calc over UNO.

scripts/verify-libreoffice.sh feeds this file to LibreOffice's own Python on
stdin, with a JOB line in front that carries the fixtures. To check every
fixture on a machine with LibreOffice, run it with that Python from the
repository root, for example
    "C:\\Program Files\\LibreOffice\\program\\python.exe" scripts\\verify-libreoffice.py

Like verify-excel.ps1 it builds one sheet and enters each formula in G1, so
ROW(), relative R1C1 text and the like resolve the same way. Output is ASCII:
INFO <text>, FIXTURE <json>, CASE <json> (a mismatch) and DONE.
"""
import base64
import json
import os
import re
import shutil
import signal
import subprocess
import threading
import sys
import tempfile
import time
import uuid

# The sheet verify-excel.ps1 builds; src/formula_fixtures.blood builds the same.
INPUTS = [('East', 'Open', 100, 2), ('East', 'Closed', 250, 3), ('West', 'Open', 75, 1),
          ('North', 'Open', 40, 4), ('East', 'Open', 60, 2)]
HEADINGS = ['Region', 'Units', 'Net sales', 'Unit #', 'Tax[USD]', "O'Brien", '@Rate',
            'Flag:ok', '#All', 'Ro,w', 'A1', 'Gross.Amount']
REGIONS = ['East', 'West', 'North', 'South']
HEALTH = ('=SUMIF(A1:A5,"East",C1:C5)', 410)

NUMBER = re.compile(r'\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*\Z')
QUOTED = re.compile(r'("(?:[^"]|"")*"|\'(?:[^\']|\'\')*\')')
CALL = re.compile(r'(?<![A-Za-z0-9_.])([A-Za-z][A-Za-z0-9_.]*)(?=\s*\()')


def same(expected, actual):
    """verify-excel.ps1's test: numbers within 1e-9, anything else exactly."""
    if isinstance(actual, float):
        return bool(NUMBER.match(expected)) and abs(actual - float(expected)) < 1e-9
    return actual == expected


def excel_prefixes(entries):
    """Map XLOOKUP to _xlfn.XLOOKUP and SORT to _xlfn._xlws.SORT, from the
    names LibreOffice's OOXML import expects for newer functions."""
    names = [e.Name for e in entries]
    plain = {n.upper() for n in names if not n.startswith('_')}
    prefixes = {}
    for name in names:
        bare = name
        for part in ('_xlfn.', '_xlws.'):
            if bare.lower().startswith(part):
                bare = bare[len(part):]
        if bare != name and bare.upper() not in plain:
            prefixes[bare.upper()] = name
    return prefixes


def excel_names(formula, prefixes):
    """Write function names the way Excel stores them in a workbook."""
    parts = QUOTED.split(formula)
    for i in range(0, len(parts), 2):
        parts[i] = CALL.sub(lambda m: prefixes.get(m.group(1).upper(), m.group(1)), parts[i])
    return ''.join(parts)


def emit(kind, **data):
    print(kind, json.dumps(data, ensure_ascii=True), flush=True)


def info(text):
    print('INFO', text.encode('ascii', 'backslashreplace').decode('ascii'), flush=True)


def soffice_path(job):
    if job.get('soffice'):
        return job['soffice']
    # LibreOffice's Python lives beside soffice on Windows and Linux.
    here = os.path.dirname(sys.executable)
    for candidate in (os.path.join(here, 'soffice.exe'), os.path.join(here, 'soffice'),
                      os.path.join(here, '..', 'MacOS', 'soffice')):
        if os.path.exists(candidate):
            return candidate
    raise RuntimeError('soffice not found beside ' + sys.executable)


def start_office(soffice):
    """Start a private headless soffice with its own profile and pipe, so it
    never attaches to a LibreOffice someone else has open."""
    import uno
    from com.sun.star.connection import NoConnectException
    profile = tempfile.mkdtemp(prefix='sheets-libreoffice-')
    pipe = 'sheets' + uuid.uuid4().hex
    args = [soffice, '--headless', '--invisible', '--nologo', '--nodefault', '--norestore',
            '--nolockcheck', '-env:UserInstallation=' + uno.systemPathToFileUrl(profile),
            '--accept=pipe,name=%s;urp;StarOffice.ComponentContext' % pipe]
    extra = {} if os.name == 'nt' else {'start_new_session': True}
    proc = subprocess.Popen(args, stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL,
                            stderr=subprocess.DEVNULL, **extra)
    local = uno.getComponentContext()
    resolver = local.ServiceManager.createInstanceWithContext('com.sun.star.bridge.UnoUrlResolver', local)
    deadline = time.monotonic() + 180
    while True:
        try:
            ctx = resolver.resolve('uno:pipe,name=%s;urp;StarOffice.ComponentContext' % pipe)
            break
        except NoConnectException:
            if proc.poll() is not None:
                shutil.rmtree(profile, ignore_errors=True)
                raise RuntimeError('soffice exited with %s before accepting a connection' % proc.returncode)
            if time.monotonic() > deadline:
                stop_office(proc, None, profile)
                raise RuntimeError('soffice did not accept a connection in 180 seconds')
            time.sleep(0.25)
    desktop = ctx.ServiceManager.createInstanceWithContext('com.sun.star.frame.Desktop', ctx)
    return proc, ctx, desktop, profile


def office_version(ctx):
    from com.sun.star.beans import PropertyValue
    try:
        provider = ctx.ServiceManager.createInstanceWithContext(
            'com.sun.star.configuration.ConfigurationProvider', ctx)
        path = PropertyValue()
        path.Name, path.Value = 'nodepath', '/org.openoffice.Setup/Product'
        product = provider.createInstanceWithArguments(
            'com.sun.star.configuration.ConfigurationAccess', (path,))
        return product.getByName('ooSetupVersionAboutBox')
    except Exception:
        return '(version unknown)'


def kill_tree(proc):
    """Kill the soffice this script started and its children, nothing else."""
    if os.name == 'nt':
        subprocess.call(['taskkill', '/PID', str(proc.pid), '/T', '/F'],
                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        try:
            os.killpg(proc.pid, signal.SIGKILL)
        except ProcessLookupError:
            pass


def stop_office(proc, desktop, profile, grace=30):
    if desktop is not None:
        try:
            desktop.terminate()
        except Exception:
            pass  # The bridge often closes before terminate() returns.
    try:
        proc.wait(timeout=grace)
    except subprocess.TimeoutExpired:
        info('soffice %d did not quit in %d seconds; killing it' % (proc.pid, grace))
        kill_tree(proc)
        try:
            proc.wait(timeout=60)
        except subprocess.TimeoutExpired:
            info('soffice %d is still running' % proc.pid)
    shutil.rmtree(profile, ignore_errors=True)


class Calc:
    """One unsaved Calc document that evaluates formulas in G1."""

    def __init__(self, desktop, job):
        import uno
        from com.sun.star.beans import PropertyValue
        const = uno.getConstantByName
        self.uno = uno
        hidden = PropertyValue()
        hidden.Name, hidden.Value = 'Hidden', True
        self.doc = desktop.loadComponentFromURL('private:factory/scalc', '_blank', 0, (hidden,))
        # Formulas compute only when calculateAll() asks: a hard recalculation
        # of every cell, so nothing is left from the previous formula.
        self.doc.enableAutomaticCalculation(False)
        # The settings LibreOffice gives a workbook it imports from Excel:
        # criteria ignore case, match whole cells and take wildcards.
        for key, value in (('IgnoreCase', True), ('MatchWholeCell', True), ('RegularExpressions', False),
                           ('Wildcards', True), ('LookUpLabels', False), ('CalcAsShown', False)):
            setattr(self.doc, key, value)
        self.sheet = self.doc.Sheets.getByIndex(0)
        self.cell = self.sheet.getCellByPosition(6, 0)
        self.target = self.sheet.getCellRangeByName('G1')
        self.array = job.get('entry', 'array') == 'array'
        self.parser = self.doc.createInstance('com.sun.star.sheet.FormulaParser')
        mapper = self.doc.createInstance('com.sun.star.sheet.FormulaOpCodeMapper')
        functions = const('com.sun.star.sheet.FormulaMapGroup.FUNCTIONS')
        if job.get('grammar', 'ooxml') == 'ooxml':
            # Parse as LibreOffice reads formulas from an Excel workbook.
            self.parser.FormulaConvention = const('com.sun.star.sheet.AddressConvention.XL_OOX')
            self.prefixes = excel_prefixes(mapper.getAvailableMappings(
                const('com.sun.star.sheet.FormulaLanguage.OOXML'), functions))
        else:
            # Calc's English function names with Excel separators and A1 references.
            language = const('com.sun.star.sheet.FormulaLanguage.XL_ENGLISH')
            self.parser.FormulaConvention = const('com.sun.star.sheet.AddressConvention.XL_A1')
            self.parser.CompileEnglish = True
            self.parser.OpCodeMap = (
                mapper.getAvailableMappings(language, const('com.sun.star.sheet.FormulaMapGroup.SPECIAL')) +
                mapper.getAvailableMappings(language, const('com.sun.star.sheet.FormulaMapGroup.ALL_EXCEPT_SPECIAL')))
            self.prefixes = {}
        self.value = const('com.sun.star.sheet.FormulaResult.VALUE')
        self.table_sheet = None
        for i, row in enumerate(INPUTS):
            for j, v in enumerate(row):
                self.put(self.sheet.getCellByPosition(j, i), v)

    @staticmethod
    def put(cell, v):
        # verify-excel.ps1 assigns strings to Value2, which Excel parses as typed.
        if isinstance(v, str):
            cell.setString(v)
        else:
            cell.setValue(v)

    def evaluate(self, formula):
        text = excel_names(formula[1:] if formula.startswith('=') else formula, self.prefixes)
        tokens = self.parser.parseFormula(text, self.cell.CellAddress)
        if self.array:
            # Formula2 evaluates without implicit intersection; a 1x1 array
            # formula does the same and keeps the top-left value of an array.
            self.target.setArrayTokens(tokens)
        else:
            self.cell.setTokens(tokens)
        self.doc.calculateAll()
        if self.cell.getError():
            return self.cell.getString()  # #N/A, #NUM!, Err:502 ...
        if self.cell.FormulaResultType2 == self.value:
            shown = self.cell.getString()
            return shown if shown in ('TRUE', 'FALSE') else self.cell.getValue()
        return self.cell.getString()

    def prepare(self, name):
        if name == 'independent':
            # verify-excel.ps1 leaves these in place for later fixtures too.
            for i in range(4):
                key = float(1 + 3 * i)
                self.sheet.getCellByPosition(8, i).setValue(key)
                self.sheet.getCellByPosition(9, i).setValue(key * 10)
                self.sheet.getCellByPosition(10 + i, 0).setValue(key)
                self.sheet.getCellByPosition(10 + i, 1).setValue(key * 10)
        if name == 'structured':
            # An Orders table with a totals row on a sheet before this one,
            # as Worksheets.Add() and ListObjects.Add() make it in Excel.
            self.doc.Sheets.insertNewByName('Sales Data', 0)
            table = self.doc.Sheets.getByName('Sales Data')
            for j, heading in enumerate(HEADINGS):
                table.getCellByPosition(j, 0).setString(heading)
            for i in range(1, 5):
                table.getCellByPosition(0, i).setString(REGIONS[i - 1])
                for j in range(2, len(HEADINGS) + 1):
                    table.getCellByPosition(j - 1, i).setValue(float(10 * i + j))
            table.getCellByPosition(0, 5).setString('Totals')
            for j in range(1, len(HEADINGS)):
                column = chr(ord('A') + j)
                table.getCellByPosition(j, 5).setFormula('=SUBTOTAL(109;%s2:%s5)' % (column, column))
            area = self.uno.createUnoStruct('com.sun.star.table.CellRangeAddress')
            area.Sheet, area.StartColumn, area.StartRow, area.EndColumn, area.EndRow = 0, 0, 0, 11, 5
            self.doc.DatabaseRanges.addNewByName('Orders', area)
            orders = self.doc.DatabaseRanges.getByName('Orders')
            orders.ContainsHeader = True
            orders.TotalsRow = True
            self.table_sheet = table

    def finish(self, name):
        if name == 'structured' and self.table_sheet is not None:
            self.doc.DatabaseRanges.removeByName('Orders')
            self.doc.Sheets.removeByName('Sales Data')
            self.table_sheet = None

    def close(self):
        try:
            self.doc.close(True)
        except Exception:
            pass


class Session:
    """A soffice and its Calc document. A formula that runs past the case
    limit kills this soffice; the next one starts a fresh soffice."""

    def __init__(self, job):
        self.job = job
        self.limit = float(job.get('case_timeout', 60))
        self.proc = self.calc = None

    def start(self, name=None):
        self.proc, ctx, self.desktop, self.profile = start_office(soffice_path(self.job))
        self.calc = Calc(self.desktop, self.job)
        got = self.calc.evaluate(HEALTH[0])
        if not same(str(HEALTH[1]), got):
            raise RuntimeError('LibreOffice health check %s returned %r' % (HEALTH[0], got))
        if name is None:
            info('LibreOffice %s passed health check (%s grammar, %s entry)' % (
                office_version(ctx), self.job.get('grammar', 'ooxml'), self.job.get('entry', 'array')))
        else:
            self.calc.prepare(name)

    def evaluate(self, name, formula):
        if self.calc is None:
            self.start(name)
        fired = []

        def hung():
            fired.append(True)
            kill_tree(self.proc)
        timer = threading.Timer(self.limit, hung)
        timer.start()
        try:
            return self.calc.evaluate(formula)
        except Exception as e:
            message = str(getattr(e, 'Message', '') or e)
            crashed = self.proc.poll() is not None or 'disposed' in message.lower()
            if not fired and not crashed:
                raise
        finally:
            timer.cancel()
        if fired:
            info('%s: %s ran past %g seconds; restarting soffice' % (name, formula, self.limit))
        else:
            info('%s: soffice crashed on %s; restarting it' % (name, formula))
        self.stop()
        return 'timed out' if fired else 'crashed soffice'

    def stop(self):
        if self.calc is not None:
            self.calc.close()
        if self.proc is not None:
            stop_office(self.proc, self.desktop, self.profile)
        self.proc = self.calc = None


def check(session, name, text):
    total = matched = 0
    for line in text.splitlines():
        if not line:
            continue
        formula, expected, *rest = line.split('\t')
        if rest:
            expected = rest[0]  # Excel's own result, where Sheets differs
        total += 1
        try:
            actual = session.evaluate(name, formula)
        except Exception as e:
            actual = 'failed: %s' % (getattr(e, 'Message', '') or e)
        if same(expected, actual):
            matched += 1
        else:
            emit('CASE', fixture=name, case=total, formula=formula, expected=expected,
                 libreoffice=repr(actual) if isinstance(actual, float) else actual)
    if not total:
        raise RuntimeError('Empty fixture ' + name)
    emit('FIXTURE', name=name, matched=matched, total=total)


def run(job):
    session = Session(job)
    try:
        session.start()
        for name, text in job['fixtures'].items():
            if session.calc is not None:
                session.calc.prepare(name)
            check(session, name, text)
            if session.calc is not None:
                session.calc.finish(name)
    finally:
        session.stop()
    print('DONE', flush=True)


def repository_job():
    native_only = set(open('tests/native-only.txt', encoding='utf-8').read().splitlines())
    names = [n for n in open('tests/formulas.txt', encoding='utf-8').read().splitlines()
             if n and n not in native_only]
    fixtures = {}
    for n in names:
        with open('tests/%s.tsv' % n, encoding='utf-8') as f:
            fixtures[n] = f.read()
    return {'fixtures': fixtures}


def main():
    sys.stdout.reconfigure(errors='backslashreplace')
    # A timeout sends SIGTERM; unwind so the finally blocks stop soffice.
    signal.signal(signal.SIGTERM, lambda *_: sys.exit(143))
    job = globals().get('JOB')
    job = json.loads(base64.b64decode(job)) if job else repository_job()
    try:
        run(job)
    except Exception as e:
        import traceback
        info('FAILED %s' % (getattr(e, 'Message', '') or e))
        for line in traceback.format_exc().splitlines():
            info(line)
        sys.exit(1)


if __name__ == '__main__':
    main()
