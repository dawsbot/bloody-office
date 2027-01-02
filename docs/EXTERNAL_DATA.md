# External data and registered routines

Sheets never authorizes a network request or opens a local path named in a formula. The only requests Sheets makes are the ones you allow for [From Web](#from-web) and its Power Query refreshes. Set the following options only for workbooks you trust. Any workbook open in that process can reference data in configured sources. Cached formula results can be saved with the workbook.

## HTTPS responses and images

Use Python 3 to create a snapshot. Pass the exact public URLs you want to fetch. The helper rejects redirects, embedded credentials and fragments. It fetches up to 128 distinct resources, 8 MiB each and 32 MiB in total. Each invocation replaces the output cache only after all responses succeed.

```sh
python3 scripts/web-cache.py sample.sheetscache https://www.w3.org/2001/xml.xsd
SHEETS_WEB_CACHE="$PWD/sample.sheetscache" dist/Sheets.app/Contents/MacOS/BloodySheets
```

On Windows, launch the app from PowerShell with the same cache.

```powershell
$env:SHEETS_WEB_CACHE = (Resolve-Path .\sample.sheetscache).Path
Start-Process .\dist\Sheets.exe
```

Use `=WEBSERVICE("https://www.w3.org/2001/xml.xsd")` for the UTF-8 response. Add an image URL to the cache command and pass that exact URL to `IMAGE` for an in-cell picture. Unknown HTTPS URLs return `#BLOCKED!`. Refresh by rebuilding the cache and restarting Sheets. Avoid putting secrets in URLs.

Image sizing supports fit, stretch, original dimensions and custom dimensions. Larger pictures clip to the cell. Animation uses the first frame. Each image is limited to 4,194,304 pixels. Each workbook can decode up to 64 pictures and 16,777,216 pixels.

## RTD feed

Set `SHEETS_RTD_FILE` to a local UTF-8 TSV snapshot before launch. A producer can replace that file atomically. While configured, Sheets checks the file once per second. Each record contains the program ID, server, one or more topics and the latest value. Separate fields with tabs. Leave the second field empty for a local server. This example supplies `=RTD("Quotes",,"DEMO","last")`.

```text
Quotes		DEMO	last	23
```

Program, server and topics are case-sensitive. Values can be numbers, TRUE, FALSE or text. A leading apostrophe forces text. Sheets never evaluates feed contents as formulas. Missing topics, a disconnected file and duplicate keys return `#N/A`. Limit the file to 1 MiB and 10,000 rows. This adapter does not invoke Windows COM servers.

## Numeric registration

`=CALL(REGISTER.ID("libm","sqrt","BB"),81)` returns 9. Direct calls such as `=CALL("libm","pow","BBB",2,3)` are also supported. Microsoft documents [CALL](https://support.microsoft.com/en-us/excel/functions/call-function) for macro sheets. Sheets provides a restricted worksheet implementation with a built-in registry. Only double arguments and results are supported.

Accepted library names are libm, libm.so.6, libSystem.B.dylib, msvcrt, msvcrt.dll and ucrtbase.dll. They all select the same cross-platform math implementation. Allowed operations are fabs, sqrt, ceil, floor, exp, log, log10, sin, cos, tan, asin, acos, atan, sinh, cosh, tanh, atan2, pow and hypot. Registration IDs are local indices. No native library is loaded from a workbook.

## Get & Transform (Power Query)

Sheets opens workbooks that contain Power Query queries. It shows their cached tables and keeps the query parts byte for byte when it saves. Those parts are the DataMashup custom XML part, `xl/connections.xml`, the query tables and the tables bound to them. Open **Data → Queries & Connections** to see each query's name, where it loads and its M formula.

**Refresh** and **Refresh All** run the queries in Sheets' own M evaluator. Each loaded query replaces the contents of its destination table. The table grows or shrinks in place and keeps its `ExternalData` name in step. If the result would overwrite a cell next to the table, Sheets stops and names that cell. If a refresh adds columns, Sheets adds the matching query table fields when it saves. Sheets does not rewrite the DataMashup part. Connection-only queries are evaluated to check them but load nothing. Sheets never loads queries into the Data Model.

### Sandbox

The evaluator cannot reach files or the network on its own. Sheets reads only the files you allowed, and it reads them before the evaluator runs.

- `File.Contents(path)` stops the refresh and asks **Allow file …** or **Deny** in the Queries & Connections ribbon. Choosing a file in **From Text/CSV** allows that one path. Permissions last for the current session only and are never saved in the workbook.
- `Web.Contents` needs your approval for its origin (scheme and host), as described in [From Web](#from-web). A URL in the offline [web cache](#https-responses-and-images) is read from the cache. Any other URL is downloaded only after you allow its host, never by the evaluator itself.
- `OData.Feed`, `Sql.Database`, `Odbc.*`, `SharePoint.*`, `Web.BrowserContents` and other network sources are denied by default. After you approve one, it fails with "Sheets cannot connect to … sources yet". `Folder.Files` and `Excel.Workbook` are not supported.

### Supported M

The evaluator handles `let … in`, records, lists and `{a..b}` ranges, functions with optional parameters, `each` and `_`, `[Field]` and `{index}` access with `?`, row lookup `{[Key=…]}`, `try … otherwise`, `error`, `if`, `??`, `meta`, `is` and `as`. It also covers the arithmetic, comparison, `&`, `and`, `or` and `not` operators. Errors in individual cells stay in their cells, as in Power Query. Sheets loads those cells as blanks and reports how many it found.

Library: `#table`, `Excel.CurrentWorkbook`, `File.Contents`, `Csv.Document` (delimiter, columns, UTF-8 or Windows-1252), `Text.FromBinary`, `Web.Contents`, `Web.Page` (HTML tables only) and `Json.Document`. The Table functions are PromoteHeaders, TransformColumnTypes, SelectRows, SelectColumns, RemoveColumns, RenameColumns, ReorderColumns, AddColumn, AddIndexColumn, TransformColumns, ReplaceValue, FillDown, Sort, Group, NestedJoin (all six join kinds), ExpandTableColumn, RowCount, ColumnNames, FirstN, Skip, RemoveFirstN, Distinct, FromRecords, FromRows, FromList, ToRecords, Column and Combine. The List functions are Sum, Count, Average, Min, Max, Distinct, Select, Transform, First, Last, Contains, Sort, Combine and RemoveNulls. `Record.Field` and `Record.FieldNames` are supported. Text basics include Upper, Lower, Proper, Trim, Length, Start, End, Middle, Range, Contains, StartsWith, EndsWith, Replace, From, Combine, Split, PadStart, PadEnd, BeforeDelimiter and AfterDelimiter. Number basics include From, Round (banker's rounding by default), RoundUp, RoundDown, Abs, Mod, IntegerDivide, Power, Sqrt and ToText. `Int64.From` and `Logical.From` are supported too.

### Creating queries

- **From Text/CSV** builds the query Excel would generate: `Csv.Document(File.Contents(…))`, promoted headers and a Changed Type step that detects whole numbers, numbers and text. The result loads to a table on a new sheet.
- **From Table/Range** queries the selected table through `Excel.CurrentWorkbook()`. If the selection is not in a table, Sheets first turns the current region into one.

Queries created with From Text/CSV, From Table/Range or Existing Connections last only for the session. Saving keeps their loaded values as an ordinary table. They are not yet written to the DataMashup part, so Excel does not see them as queries. From Web queries are saved as queries (below).

### From Web

**Data → From Web** works like Excel's Basic mode. Enter a URL and choose **OK**. The **Navigator** lists what the address returns, with a preview of each:

- an HTML page: each top-level `<table>`, named by its caption or Table 0, Table 1 and so on. Sheets reads thead, tbody, tfoot, th and td cells, colspan and rowspan (the text is repeated in each covered cell) and character references. A first row in thead or made of th cells becomes the column names. Scripts, styles, comments and tables nested in a cell are skipped. Nothing on the page runs: Sheets scans the text and never loads scripts, images or other resources.
- a CSV file (a `text/csv` response or a `.csv` path): one document.
- JSON (an `application/json` response or a body that starts with `[` or `{`): a list of records, or one record.

**Load** adds the query Excel writes and loads it to a table on a new sheet:

```
let
    Source = Web.Page(Web.Contents("https://example.org/page")),
    Data0 = Source{0}[Data],
    #"Changed Type" = Table.TransformColumnTypes(Data0,{{"City", type text}, {"Rain", type text}})
in
    #"Changed Type"
```

CSV sources use `Csv.Document(Web.Contents(…),[Delimiter=",", Columns=N, Encoding=65001, QuoteStyle=QuoteStyle.None])` and Promoted Headers. JSON sources use `Json.Document(Web.Contents(…))` and `Table.FromRecords`. Each ends with a Changed Type step for whole numbers, numbers and text. Excel's JSON query uses Table.FromList and expands the records instead; Sheets' version gives the same table.

Saving writes these queries as Excel does: a DataMashup custom XML part with `Formulas/Section1.m` and load metadata, a Power Query connection in `xl/connections.xml`, a query table and its fields, `tableType="queryTable"` on the table, and an `ExternalData_N` name. Sheets reopens them as Power Query queries. A workbook that already has a DataMashup part keeps it byte for byte, so a From Web query added to it is saved as values only. The permission bindings in the part are left empty (Excel protects them with Windows DPAPI), so Excel may ask about privacy levels on the first refresh.

**Network permission.** The first connection to a host asks "Allow Sheets to connect to *host*?":

- **Allow once** allows that host for the current import or refresh only.
- **Always allow for this host** is kept in Sheets' preferences (`web-hosts-v1.txt` beside the Recent list), never in the workbook. It is offered for HTTPS only.
- **Cancel** makes no request.

The same question appears in the Queries & Connections ribbon when **Refresh**, **Refresh All** or a periodic refresh reaches a `Web.Contents` URL whose host you have not allowed, including queries in workbooks made elsewhere. Sheets never refreshes on open, even when **Refresh data when opening the file** is set. Permission is per scheme and host, so allowing `https://example.org` does not allow `http://example.org`. An http:// address asks its own question and warns that the data is not encrypted.

Each request is a single GET. Sheets sends no credentials, cookies or request body, refuses URLs with a user name or password, and downloads at most 10 MB within 30 seconds. It follows a redirect only to the same scheme and host, at most five times. A redirect to another host stops with a **Go to …** button, which asks before connecting to the new host.

**Security note.** Blood's own TLS packages (`tls`, `http.tls`) are unaudited and not for production, so Sheets does not use them. The request runs the operating system's curl (`/usr/bin/curl` on macOS, `System32\curl.exe` on Windows) with the system TLS library, `-q` so no `.curlrc` is read, `--proto` limited to the URL's own scheme, `--max-redirs 0`, `--max-filesize` and `--max-time`. All network code is in `src/web_fetch.blood`. Tests and `--verify-ribbon` use a fake network and never start curl.

Advanced mode (URL parts, HTTP headers), authentication, the Web View and `Web.BrowserContents` are not supported.

**Data → From Picture** needs Excel's online text recognition service. Sheets works offline, so it only says that it does not support it.

### Connections

**Data → Existing Connections** lists the connections in `xl/connections.xml` and the workbook's tables. Choose one, then **Table** to load it at a cell (for example `=$J$1`, or `'Sheet 2'!C3`) or on a new worksheet, or **Only Create Connection** to add a connection-only query for a table. Sheets builds a session query for the choice and runs the same refresh as Power Query:

- A Power Query connection loads a query that reads the existing one.
- A text connection reads its `sourceFile` with `File.Contents`, which asks **Allow file …** or **Deny** first.
- An ODBC or OLE DB connection asks to allow the source by its connection name. After you allow it, it fails with "Sheets cannot connect to … sources yet". The query uses the connection's name and command text, never its connection string or password.

The new table needs an empty cell and the empty cell below it. Like other queries made in Sheets, it is saved as an ordinary table.

**Data → Recent Sources** lists up to 20 text files and workbooks you imported from, newest first. The list is kept beside Sheets' Recent list (`recent-sources-v1.txt`), not in the workbook, and holds only the kind and local path of each source. URLs, relative paths and other file types are never added. A text source starts the From Text/CSV import and asks before reading a file not yet allowed this session. A workbook asks **Allow** or **Deny** before Sheets opens it.

**Data → Queries & Connections → Properties** shows the selected query's connection, with Previous and Next for the others. It edits the name, description, **Enable background refresh**, **Refresh every N minutes** (1 to 32767), **Refresh data when opening the file**, **Save password**, the command text (OLE DB and ODBC) or text file, and the query table's **Adjust column width** and **Preserve cell formatting**. A password is never shown. Turning **Save password** off also removes `Password=` and `PWD=` from the connection string. On save, Sheets rewrites only the attributes that changed, placing new ones in schema order, and keeps every other attribute and child element byte for byte.

Connections that refresh every N minutes refresh their queries while Sheets is open. A periodic refresh waits while a permission request is open, skips a query whose source you denied, and cannot read a source you have not allowed. Sheets does not refresh on open: it says which connections want it and waits for **Refresh All**. Sheets does not apply Adjust column width or Preserve cell formatting itself; they are saved for Excel.

`scripts/verify-workbook.sh --connections` edits the fixture's connection properties and checks them in desktop Excel. On 2 January 2027 the first run showed that Excel 16 (build 20729) reads Refresh data when opening the file and Enable background refresh from the query table, not the connection. Sheets now writes both, as Excel does, and the rerun matched every property. Excel saves the connections sorted by name.

### Known gaps

Dates, times, durations and date types are not supported. `type date` conversions produce cell errors, and `#date` is unknown. Number and text formatting follows en-US only. Custom comparers and key-equality functions are ignored except `Comparer.OrdinalIgnoreCase` in Text.Contains, StartsWith and EndsWith. Query folding, privacy levels, parameters and functions defined as queries have not been tested. Neither have the Query Editor, load-destination changes or undo for a refresh. Refreshing clears that sheet's undo history, as Excel does.

### Verification status

The fixture [tests/power_query/sales.xlsx](../tests/power_query/sales.xlsx) is generated by `scripts/power-query-fixtures.py` in the layout Excel writes. Its cached results were computed in Python and match Sheets' own refresh. Desktop Excel has not yet opened, refreshed or re-saved the fixture or a workbook saved by Sheets, because the lab machine was unavailable. So byte preservation is tested, but Excel's acceptance of refreshed query tables and the numeric results are unverified. Workbooks with From Web queries saved by Sheets have not been opened in Excel either. There is no lab check for them, because Power Query on the lab machine cannot use Windows DPAPI (see [tests/README.md](../tests/README.md)). Text.From number formatting and the default join kinds are also unverified.

## Data Model

**Data → Relationships** and **Data → Manage Data Model** keep a list of
model tables and relationships on the workbook (`src/data_model.blood`).
A relationship `Sales[RegionID] → Regions[RegionID]` looks up the related
table, whose column must hold unique values, as Excel requires.

A PivotTable from **Manage Data Model → PivotTable** takes its row field
from any model table and sums a field of the fact table. Sheets follows the
active relationships from the fact table to the row field's table, one
direction only, which is Power Pivot's default filtering, and puts rows
without a match under (blank). The result equals a PivotTable over a lookup
column (VLOOKUP) in the fact table; a test checks this. There is no DAX
engine, so measures and calculated columns are missing.

Storage:

- Excel saves a Data Model as `xl/model/item.data` (a compressed VertiPaq
  backup), the `ThisWorkbookDataModel` connection, an `x15:dataModel`
  element in workbook.xml's extLst listing `x15:modelTables` and
  `x15:modelRelationships`, and OLAP pivot caches. Sheets keeps all of them
  byte for byte, reads the tables and relationships from the extLst and
  shows them read-only. Inactive relationships exist only in item.data, so
  Sheets does not see them.
- Sheets cannot write item.data. Excel loads the model from that part, and
  MS-XLSX ties each modelTable to a connection of the model, so a
  dataModel without item.data would not give Excel a model it can load. A
  model Sheets makes is therefore written as `x15:dataModel` inside an
  extension with Sheets' own URI, which Excel ignores under the extLst
  rules, with `sheets:active="0"` on inactive relationships. Its PivotTable
  is saved as a regular worksheet cache whose records are the merged rows
  (Region and Amount) with `refreshOnLoad="0"`, so Excel shows the same
  totals without a model. Refreshing it in Excel would read only the fact
  table. `./scripts/verify-workbook.sh --data-model` checks that Excel opens
  the file without repair and compares the totals; it has not been run yet.

