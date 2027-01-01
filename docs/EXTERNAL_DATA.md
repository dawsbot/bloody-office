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
