# Query a workbook table with CUBE formulas

Sheets provides a local adapter for the seven CUBE functions. Create an Excel table named `Orders` with the following values, then enter these formulas outside the table. The connection string `Local:Orders` selects that table. It reads all data rows, excluding headers and totals.

| Region | Stage | Sales | Sales Goal |
|---|---|---:|---:|
| West | Open | 10 | 20 |
| East | Open | 20 | 20 |
| West | Closed | 15 | 10 |
| North | Open | 40 | 30 |

| Cell | Formula | Result |
|---|---|---|
| F1 | `=CUBEMEMBER("Local:Orders","[Region].&[West]","Pacific")` | Pacific |
| F2 | `=CUBEMEMBER("Local:Orders","[Measures].[Sales]")` | Sales |
| F3 | `=CUBEVALUE("Local:Orders",F1,F2)` | 25 |
| F4 | `=CUBESET("Local:Orders","[Region].Members","Regions",2,F2)` | Regions |
| F5 | `=CUBESETCOUNT(F4)` | 3 |
| F6 | `=CUBERANKEDMEMBER("Local:Orders",F4,1)` | North |
| F7 | `=CUBEMEMBERPROPERTY("Local:Orders",F1,"MEMBER_CAPTION")` | West |
| F8 | `=CUBEKPIMEMBER("Local:Orders","Sales",2,"Target")` | Target |
| F9 | `=CUBEVALUE("Local:Orders",F8,F1)` | 30 |

Captions change the displayed label. A direct cell reference or nested CUBE expression passes the underlying member or set to another CUBE formula. Table edits update results and rankings on recalculation.

## Supported expressions

- Each column defines a flat dimension. Use `[Region].&[West]`, `[Region].[West]` or `[Orders].[Region].&[West]`. Use `[Region].Members` or `[Region].[All].Children` for distinct items in source order.
- Parenthesized tuples intersect different dimensions. Sets in braces combine matching rows once. For example, `=CUBEVALUE("Local:Orders","{[Region].[East],[Region].[West]}","[Stage].[Open]","[Measures].[Sales]")` returns 30.
- The default measure sums the first column containing numbers. A bare measure name sums that column. The prefixes `Sum of`, `Average of`, `Count of`, `Min of`, and `Max of` select other aggregations. Count includes nonblank values. A query matching no rows returns empty text.
- Set sort codes 1 and 2 sort by a single measure ascending and descending. Codes 3 and 4 sort captions, 5 and 6 use source order, and 0 keeps the input order. Ranks start at 1.
- Member properties include `MEMBER_CAPTION`, `MEMBER_UNIQUE_NAME`, `MEMBER_KEY`, and `DIMENSION_UNIQUE_NAME`. A column name can be a property when its value is the same for every row of the member.
- KPI properties map to columns by convention. For a KPI named Sales, codes 1 and 2 sum Sales and Sales Goal. Codes 3, 4 and 5 average Sales Status, Sales Trend and Sales Weight. Code 6 returns the maximum serial date in Sales Time. The table supplies these values.

## Compatibility limits

The adapter uses one local table per query. It has no network client, server sessions, imported Power Pivot model, relationships, calculated MDX members, or general MDX evaluator. An unknown connection returns `#N/A`. A missing member or invalid hierarchy returns `#N/A`.

Sheets saves the table and formulas in XLSX and reconstructs the local connection on reopen. Excel requires its own configured OLAP connection and does not create one from the `Local:` prefix. Recalculating those formulas in Excel can return `#N/A`. The positive local-model tests run in Sheets. The Excel fixture checks missing connections separately.

Microsoft documents the underlying [CUBEVALUE](https://support.microsoft.com/en-us/excel/functions/cubevalue-function), [CUBESET](https://support.microsoft.com/en-us/excel/functions/cubeset-function) and [CUBEKPIMEMBER](https://support.microsoft.com/en-us/excel/functions/cubekpimember-function) arguments.
