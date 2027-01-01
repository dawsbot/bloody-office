# Local entities and dot functions

Sheets evaluates local fields in formulas. It never contacts a data provider. These examples follow [Microsoft's data types and dot functions guide](https://support.microsoft.com/en-us/excel/data-types-dot-functions).

| Formula | Result |
| --- | --- |
| `=ENTITY("Ada","Team","Design","Hours",12.5)` in A1 | Displays Ada and retains two typed fields |
| `=A1.Team` or `=FIELDVALUE(A1,"team")` | Design |
| `=A1.SetFields("Team","Sales").Team` | Sales. A1 still has Design |
| `=A1.GetFields()` | Two columns of names and values, sorted by name |
| `=A1.Hours.SetNumberFormat("0.00")` | Displays 12.50 with General formatting and calculates as 12.5 |
| `=Staff[#Entities]` | One entity per data row. The first column supplies its title |
| `=(30).SetFields("Unit","kg").Unit` | kg |

Read fields containing spaces with brackets, as in `=A1.[Start date]`. Names ignore case. Missing fields return `#FIELD!`. `.HasField()`, `.GetFieldNames()`, `.GetFieldValues()`, `.RemoveFields()` and `.SetEntityText()` work on local values. Direct field references retain the source cell's number format. Arithmetic drops metadata. `.SetIcon()` uses [Microsoft's index numbers](https://support.microsoft.com/en-us/excel/functions/icons-you-can-use-with-seticon) and approximate Unicode symbols. Font coverage varies by desktop.

## Verification and limits

Run `blood test` to cover the local examples in `tests/entities_native.tsv`, edits, spill ranges, linked sheets and formula save/reopen. These beta features have no independent comparison against the installed Excel build. Keep the native fixture out of the Excel comparison list.

Sheets rebuilds values from formulas on reopen. Native Excel rich data caches, linked data types, image fields, interactive cards and Excel's dot formula storage have no verified interchange support. Multi-field extraction from an array may return `#CALC!` when it would require nested spills. Functions that reorder arrays may drop scalar metadata. Preferred display formats use Sheets' existing number format support plus quoted unit prefixes and suffixes.
