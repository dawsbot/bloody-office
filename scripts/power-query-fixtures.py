"""Build the Power Query fixture workbooks in tests/power_query.

The packages follow the layout Excel 365 writes for Get & Transform queries:
a DataMashup custom XML part (MS-QDEFF), xl/connections.xml, query tables
and tables bound to them. The cached results in each query table are
computed here in Python. They have not yet been refreshed in desktop Excel,
so treat them as unverified until scripts/verify-power-query.ps1 runs.

Usage: python3 scripts/power-query-fixtures.py tests/power_query
"""
import base64
import io
import struct
import sys
from pathlib import Path
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZIP_DEFLATED, ZipInfo

MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG = 'http://schemas.openxmlformats.org/package/2006/relationships'
BOM = '\ufeff'

ORDERS = [
    ['Region', 'Product', 'Units', 'Price'],
    ['East', 'Pens', 12, 1.5],
    ['West', 'Paper', 4, 6.25],
    ['East', 'Ink', 3, 9],
    ['North', 'Pens', 20, 1.5],
    ['West', 'Pens', 7, 1.5],
    ['East', 'Paper', 2, 6.25],
]

SALES_M = '''let
    Source = Excel.CurrentWorkbook(){[Name="Orders"]}[Content],
    #"Changed Type" = Table.TransformColumnTypes(Source,{{"Region", type text}, {"Product", type text}, {"Units", Int64.Type}, {"Price", type number}}),
    #"Added Revenue" = Table.AddColumn(#"Changed Type", "Revenue", each [Units] * [Price], type number),
    #"Grouped Rows" = Table.Group(#"Added Revenue", {"Region"}, {{"Orders", each Table.RowCount(_), Int64.Type}, {"Revenue", each List.Sum([Revenue]), type number}}),
    #"Sorted Rows" = Table.Sort(#"Grouped Rows",{{"Revenue", Order.Descending}})
in
    #"Sorted Rows"'''

MANAGERS_M = '''let
    Source = #table({"Region", "Manager"}, {{"East", "Ada"}, {"West", "Grace"}, {"North", "Linus"}})
in
    Source'''

REPORT_M = '''let
    Source = RegionTotals,
    Merged = Table.NestedJoin(Source, {"Region"}, Managers, {"Region"}, "Managers", JoinKind.LeftOuter),
    Expanded = Table.ExpandTableColumn(Merged, "Managers", {"Manager"}, {"Manager"}),
    Large = Table.SelectRows(Expanded, each [Revenue] >= 20),
    Chosen = Table.SelectColumns(Large, {"Region", "Manager", "Revenue"}),
    Renamed = Table.RenameColumns(Chosen, {{"Revenue", "Sales"}}),
    Labeled = Table.AddColumn(Renamed, "Label", each Text.Upper([Region]) & " - " & Text.From(Number.Round([Sales], 0)), type text)
in
    Labeled'''


def region_totals():
    totals = {}
    for region, _, units, price in ORDERS[1:]:
        count, revenue = totals.get(region, (0, 0.0))
        totals[region] = (count + 1, revenue + units * price)
    rows = [[r, c, v] for r, (c, v) in totals.items()]
    rows.sort(key=lambda row: -row[2])
    return [['Region', 'Orders', 'Revenue']] + rows


def report():
    managers = {'East': 'Ada', 'West': 'Grace', 'North': 'Linus'}
    rows = []
    for region, _, revenue in region_totals()[1:]:
        if revenue >= 20:
            label = f'{region.upper()} - {round(revenue):d}'
            rows.append([region, managers[region], revenue, label])
    return [['Region', 'Manager', 'Sales', 'Label']] + rows


def col(i):
    name = ''
    i += 1
    while i:
        i, r = divmod(i - 1, 26)
        name = chr(65 + r) + name
    return name


def area(rows):
    return f'A1:{col(len(rows[0]) - 1)}{len(rows)}'


def absolute(rows):
    return f'$A$1:${col(len(rows[0]) - 1)}${len(rows)}'


def number(v):
    return repr(v) if isinstance(v, float) and v != int(v) else str(int(v))


def sheet_xml(rows, tables):
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<worksheet xmlns="{MAIN}" xmlns:r="{REL}">',
           f'<dimension ref="{area(rows)}"/><sheetData>']
    for y, row in enumerate(rows):
        out.append(f'<row r="{y + 1}">')
        for x, v in enumerate(row):
            ref = f'{col(x)}{y + 1}'
            if isinstance(v, str):
                out.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(v)}</t></is></c>')
            else:
                out.append(f'<c r="{ref}"><v>{number(v)}</v></c>')
        out.append('</row>')
    out.append('</sheetData>')
    if tables:
        out.append(f'<tableParts count="{tables}">')
        for i in range(tables):
            out.append(f'<tablePart r:id="rId{i + 1}"/>')
        out.append('</tableParts>')
    out.append('</worksheet>')
    return ''.join(out)


def table_xml(n, name, rows, query):
    columns = rows[0]
    kind = ' tableType="queryTable"' if query else ''
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<table xmlns="{MAIN}" id="{n}" name="{name}" displayName="{name}" ref="{area(rows)}"{kind} totalsRowShown="0">',
           f'<autoFilter ref="{area(rows)}"/><tableColumns count="{len(columns)}">']
    for i, c in enumerate(columns):
        field = f' uniqueName="{i + 1}" queryTableFieldId="{i + 1}"' if query else ''
        out.append(f'<tableColumn id="{i + 1}"{field} name="{escape(c)}"/>')
    out.append('</tableColumns><tableStyleInfo name="TableStyleMedium7" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/></table>')
    return ''.join(out)


def query_table_xml(n, connection, columns):
    out = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<queryTable xmlns="{MAIN}" name="ExternalData_{n}" autoFormatId="16" applyNumberFormats="0" applyBorderFormats="0" applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="0" connectionId="{connection}">',
           f'<queryTableRefresh nextId="{len(columns) + 1}"><queryTableFields count="{len(columns)}">']
    for i, c in enumerate(columns):
        out.append(f'<queryTableField id="{i + 1}" name="{escape(c)}" tableColumnId="{i + 1}"/>')
    out.append('</queryTableFields></queryTableRefresh></queryTable>')
    return ''.join(out)


def connection(n, name, loaded):
    location = f'Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location={name};Extended Properties=""'
    flags = ' background="1" saveData="1"' if loaded else ' background="1"'
    return (f'<connection id="{n}" keepAlive="1" name="Query - {escape(name)}" description="Connection to the &apos;{escape(name)}&apos; query in the workbook." type="5" refreshedVersion="{8 if loaded else 0}"{flags}>'
            f'<dbPr connection="{escape(location, {chr(34): "&quot;"})}" command="SELECT * FROM [{escape(name)}]"/></connection>')


def opc(files):
    buf = io.BytesIO()
    with ZipFile(buf, 'w', ZIP_DEFLATED) as z:
        for name, data in files:
            info = ZipInfo(name, date_time=(2026, 12, 31, 0, 0, 0))
            info.compress_type = ZIP_DEFLATED
            z.writestr(info, data)
    return buf.getvalue()


def entry(kind, value):
    return f'<Entry Type="{kind}" Value="{escape(value)}" />'


def mashup(queries):
    section = 'section Section1;\r\n'
    for name, m, _ in queries:
        ident = name if name.isidentifier() else f'#"{name}"'
        section += f'\r\nshared {ident} = {m.replace(chr(10), chr(13) + chr(10))};'
    package = opc([
        ('[Content_Types].xml', '<?xml version="1.0" encoding="utf-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="xml" ContentType="text/xml" /><Default Extension="m" ContentType="application/x-ms-m" /></Types>'),
        ('Config/Package.xml', '<?xml version="1.0" encoding="utf-8"?><Package xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><Version>1.0.0.0</Version><MinVersion>1.0.0.0</MinVersion><Culture>en-US</Culture></Package>'),
        ('Formulas/Section1.m', section),
    ])
    permissions = (BOM + '<?xml version="1.0" encoding="utf-8"?><PermissionList xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema"><CanEvaluateFuturePackages>false</CanEvaluateFuturePackages><FirewallEnabled>true</FirewallEnabled></PermissionList>').encode('utf-8')
    items = ['<Item><ItemLocation><ItemType>AllFormulas</ItemType><ItemPath /></ItemLocation><StableEntries /></Item>']
    for name, _, target in queries:
        stable = [entry('IsPrivate', 'l0'), entry('ResultType', 'sTable'), entry('BufferNextRefresh', 'l1')]
        if target:
            stable += [entry('FillEnabled', 'l1'), entry('FillObjectType', 'sTable'), entry('FillToDataModelEnabled', 'l0'),
                       entry('FillTarget', 's' + target), entry('FillStatus', 'sComplete')]
        else:
            stable += [entry('FillEnabled', 'l0'), entry('FillObjectType', 'sConnectionOnly'), entry('FillToDataModelEnabled', 'l0')]
        items.append(f'<Item><ItemLocation><ItemType>Formula</ItemType><ItemPath>Section1/{escape(name)}</ItemPath></ItemLocation><StableEntries>{"".join(stable)}</StableEntries></Item>')
    metadata_xml = (BOM + '<?xml version="1.0" encoding="utf-8"?><LocalPackageMetadataFile xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema"><Items>' + ''.join(items) + '</Items></LocalPackageMetadataFile>').encode('utf-8')
    metadata = struct.pack('<II', 0, len(metadata_xml)) + metadata_xml + struct.pack('<I', 0)
    blob = (struct.pack('<II', 0, len(package)) + package + struct.pack('<I', len(permissions)) + permissions +
            struct.pack('<I', len(metadata)) + metadata + struct.pack('<I', 0))
    text = '<?xml version="1.0" encoding="utf-16"?><DataMashup xmlns="http://schemas.microsoft.com/DataMashup">' + base64.b64encode(blob).decode('ascii') + '</DataMashup>'
    return BOM.encode('utf-16-le') + text.encode('utf-16-le')


def workbook(path, sheets, queries, loaded):
    """sheets: (name, rows, [(table, query connection or None)])."""
    files = []
    types = ['<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
             '<Default Extension="xml" ContentType="application/xml"/>',
             '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
             '<Override PartName="/xl/connections.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.connections+xml"/>',
             '<Override PartName="/customXml/itemProps1.xml" ContentType="application/vnd.openxmlformats-officedocument.customXmlProperties+xml"/>']
    wb_rels = [f'<Relationship Id="rIdC" Type="{REL}/connections" Target="connections.xml"/>',
               f'<Relationship Id="rIdX" Type="{REL}/customXml" Target="../customXml/item1.xml"/>']
    sheet_tags, names = [], []
    table_n = query_n = 0
    for i, (name, rows, tables) in enumerate(sheets):
        files.append((f'xl/worksheets/sheet{i + 1}.xml', sheet_xml(rows, len(tables))))
        types.append(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        wb_rels.append(f'<Relationship Id="rId{i + 1}" Type="{REL}/worksheet" Target="worksheets/sheet{i + 1}.xml"/>')
        sheet_tags.append(f'<sheet name="{name}" sheetId="{i + 1}" r:id="rId{i + 1}"/>')
        sheet_rels = []
        for j, (table, conn) in enumerate(tables):
            table_n += 1
            files.append((f'xl/tables/table{table_n}.xml', table_xml(table_n, table, rows, conn is not None)))
            types.append(f'<Override PartName="/xl/tables/table{table_n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"/>')
            sheet_rels.append(f'<Relationship Id="rId{j + 1}" Type="{REL}/table" Target="../tables/table{table_n}.xml"/>')
            if conn is not None:
                query_n += 1
                files.append((f'xl/queryTables/queryTable{query_n}.xml', query_table_xml(query_n, conn, rows[0])))
                types.append(f'<Override PartName="/xl/queryTables/queryTable{query_n}.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.queryTable+xml"/>')
                files.append((f'xl/tables/_rels/table{table_n}.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/queryTable" Target="../queryTables/queryTable{query_n}.xml"/></Relationships>'))
                names.append(f'<definedName name="ExternalData_{query_n}" localSheetId="{i}" hidden="1">\'{name}\'!{absolute(rows)}</definedName>')
        if sheet_rels:
            files.append((f'xl/worksheets/_rels/sheet{i + 1}.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG}">{"".join(sheet_rels)}</Relationships>'))
    defined = f'<definedNames>{"".join(names)}</definedNames>' if names else ''
    files.append(('xl/workbook.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<workbook xmlns="{MAIN}" xmlns:r="{REL}"><sheets>{"".join(sheet_tags)}</sheets>{defined}<calcPr calcId="191029"/></workbook>'))
    files.append(('xl/_rels/workbook.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG}">{"".join(wb_rels)}</Relationships>'))
    conns = ''.join(connection(i + 1, name, name in loaded) for i, (name, _, _) in enumerate(queries))
    files.append(('xl/connections.xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<connections xmlns="{MAIN}">{conns}</connections>'))
    files.append(('customXml/item1.xml', mashup(queries)))
    files.append(('customXml/itemProps1.xml', '<?xml version="1.0" encoding="UTF-8" standalone="no"?>\r\n<ds:datastoreItem ds:itemID="{4C2E1F0B-7D8A-4E55-9C1B-0F6A3B2D9E11}" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml"><ds:schemaRefs/></ds:datastoreItem>'))
    files.append(('customXml/_rels/item1.xml.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/customXmlProps" Target="itemProps1.xml"/></Relationships>'))
    files.append(('[Content_Types].xml', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">{"".join(types)}</Types>'))
    files.append(('_rels/.rels', f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="{PKG}"><Relationship Id="rId1" Type="{REL}/officeDocument" Target="xl/workbook.xml"/></Relationships>'))
    files.sort(key=lambda f: (f[0] != '[Content_Types].xml', f[0]))
    path.write_bytes(opc([(n, d.encode('utf-8') if isinstance(d, str) else d) for n, d in files]))


def main():
    out = Path(sys.argv[1] if len(sys.argv) > 1 else 'tests/power_query')
    out.mkdir(parents=True, exist_ok=True)
    queries = [('RegionTotals', SALES_M, 'RegionTotals'), ('Managers', MANAGERS_M, ''), ('Report', REPORT_M, 'Report')]
    # Connection ids follow the query order: RegionTotals=1, Managers=2, Report=3.
    workbook(out / 'sales.xlsx', [
        ('Orders', ORDERS, [('Orders', None)]),
        ('Summary', region_totals(), [('RegionTotals', 1)]),
        ('Report', report(), [('Report', 3)]),
    ], queries, {'RegionTotals', 'Report'})


if __name__ == '__main__':
    main()
