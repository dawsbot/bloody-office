# External data and registered routines

Sheets never authorizes a network request or opens a local path named in a formula. Set the following options only for workbooks you trust. Any workbook open in that process can reference data in configured sources. Cached formula results can be saved with the workbook.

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
- `Web.Contents` needs your approval for its HTTPS origin. After you approve it, the response still comes only from the offline [web cache](#https-responses-and-images). Sheets never makes the request.
- `OData.Feed`, `Sql.Database`, `Odbc.*`, `SharePoint.*`, `Json.Document` and other network sources are denied by default. After you approve one, it fails with "Sheets cannot connect to … sources yet". `Folder.Files` and `Excel.Workbook` are not supported.

### Supported M

The evaluator handles `let … in`, records, lists and `{a..b}` ranges, functions with optional parameters, `each` and `_`, `[Field]` and `{index}` access with `?`, row lookup `{[Key=…]}`, `try … otherwise`, `error`, `if`, `??`, `meta`, `is` and `as`. It also covers the arithmetic, comparison, `&`, `and`, `or` and `not` operators. Errors in individual cells stay in their cells, as in Power Query. Sheets loads those cells as blanks and reports how many it found.

Library: `#table`, `Excel.CurrentWorkbook`, `File.Contents`, `Csv.Document` (delimiter, columns, UTF-8 or Windows-1252), `Text.FromBinary`, `Web.Contents`. The Table functions are PromoteHeaders, TransformColumnTypes, SelectRows, SelectColumns, RemoveColumns, RenameColumns, ReorderColumns, AddColumn, AddIndexColumn, TransformColumns, ReplaceValue, FillDown, Sort, Group, NestedJoin (all six join kinds), ExpandTableColumn, RowCount, ColumnNames, FirstN, Skip, RemoveFirstN, Distinct, FromRecords, FromRows, FromList, ToRecords, Column and Combine. The List functions are Sum, Count, Average, Min, Max, Distinct, Select, Transform, First, Last, Contains, Sort, Combine and RemoveNulls. `Record.Field` and `Record.FieldNames` are supported. Text basics include Upper, Lower, Proper, Trim, Length, Start, End, Middle, Range, Contains, StartsWith, EndsWith, Replace, From, Combine, Split, PadStart, PadEnd, BeforeDelimiter and AfterDelimiter. Number basics include From, Round (banker's rounding by default), RoundUp, RoundDown, Abs, Mod, IntegerDivide, Power, Sqrt and ToText. `Int64.From` and `Logical.From` are supported too.

### Creating queries

- **From Text/CSV** builds the query Excel would generate: `Csv.Document(File.Contents(…))`, promoted headers and a Changed Type step that detects whole numbers, numbers and text. The result loads to a table on a new sheet.
- **From Table/Range** queries the selected table through `Excel.CurrentWorkbook()`. If the selection is not in a table, Sheets first turns the current region into one.

Queries created in Sheets last only for the session. Saving keeps their loaded values as an ordinary table. They are not yet written to the DataMashup part, so Excel does not see them as queries.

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

The fixture [tests/power_query/sales.xlsx](../tests/power_query/sales.xlsx) is generated by `scripts/power-query-fixtures.py` in the layout Excel writes. Its cached results were computed in Python and match Sheets' own refresh. Desktop Excel has not yet opened, refreshed or re-saved the fixture or a workbook saved by Sheets, because the lab machine was unavailable. So byte preservation is tested, but Excel's acceptance of refreshed query tables and the numeric results are unverified. Text.From number formatting and the default join kinds are also unverified.
