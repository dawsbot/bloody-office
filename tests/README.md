# Formula compatibility

Run `blood test -k compatibility --show-output` from the repository root. The fixtures contain 36,136 distinct formulas, including 35,918 checked in desktop Excel. They compare scalar results with an absolute numeric tolerance of 1e-9 and exact text or error codes. These counts measure targeted examples, not the percentage of Excel functionality implemented.

| Fixture | Cases | Source of expected results |
|---|---:|---|
| [excel.tsv](excel.tsv) | 50 | Microsoft Excel for Windows using Range.Formula2 in G1, including three expected errors |
| [independent.tsv](independent.tsv) | 718 | HyperFormula 3.1.0 for 708 cases and JavaScript Math.floor for 10 INT cases. All 718 also matched Excel for Windows. |
| [records.tsv](records.tsv) | 414 | Excel for Windows using ARRAYTOTEXT to verify entire SORT, UNIQUE and FILTER results |
| [xlookup.tsv](xlookup.tsv) | 137 | Excel for Windows, including whole columns, array queries, match modes and multi-cell returns |
| [branches.tsv](branches.tsv) | 869 | Excel array outputs for conditional branches, errors, arithmetic and comparisons |
| [math_arrays.tsv](math_arrays.tsv) | 111 | Excel results for vectorized math, omitted values and rounding |
| [dynamic_ranges.tsv](dynamic_ranges.tsv) | 202 | Excel reference operators, INDEX projections, OFFSET and lookup endpoints |
| [r1c1.tsv](r1c1.tsv) | 205 | Excel INDIRECT with absolute and relative R1C1 references from G1 |
| [text_arrays.tsv](text_arrays.tsv) | 405 | Excel arrays of strings, character codes, text conversions, delimiters and errors |
| [stat_arrays.tsv](stat_arrays.tsv) | 110 | Excel ranking, quantile and linear forecast arrays |
| [finance_precision.tsv](finance_precision.tsv) | 144 | Excel cash flows, loan periods and rate calculations |
| [structured.tsv](structured.tsv) | 168 | Excel tables, selector combinations, current rows, field ranges and escaped headers. |
| [finance_arrays.tsv](finance_arrays.tsv) | 125 | Array arguments to financial functions, including coupon dates, bond prices and yields. |
| [distribution_arrays.tsv](distribution_arrays.tsv) | 77 | Array parameters for probability distributions and inverse functions. |
| [distribution_tails.tsv](distribution_tails.tsv) | 88 | Scaled rare probabilities and inverse tails checked against independent high-precision values and Excel. |
| [sample_arrays.tsv](sample_arrays.tsv) | 19 | Z and t tests and PROB with vector parameters and fixed sample grids. |
| [date_arrays.tsv](date_arrays.tsv) | 46 | Calendars, clock values and workday arrays with fixed holiday lists. |
| [criteria_arrays.tsv](criteria_arrays.tsv) | 127 | Vector criteria, resized target ranges, blanks and full-row and column references. |
| [date_coercion.tsv](date_coercion.tsv) | 132 | Text dates, fractional clock values, serial numbers and invalid input. |
| [general_digits.tsv](general_digits.tsv) | 90 | Decimal and scientific notation in text, arrays and complex numbers. |
| [descriptive_arrays.tsv](descriptive_arrays.tsv) | 112 | Descriptive statistics, unsorted bins, array parameters and aligned full-column samples. |
| [aggregate_arrays.tsv](aggregate_arrays.tsv) | 71 | Array arguments, options and reference intersection in AGGREGATE and SUBTOTAL. |
| [numeric_literals.tsv](numeric_literals.tsv) | 105 | Fifteen significant input digits for formula literals and numeric text, with calculated precision retained. |
| [numeric_text.tsv](numeric_text.tsv) | 156 | Currency, percentages, decimal separators, dates and signed numeric text. |
| [aggregate_inputs.tsv](aggregate_inputs.tsv) | 273 | Logical and text inputs passed directly, by reference or through arrays. |
| [numeric_omissions.tsv](numeric_omissions.tsv) | 550 | Empty references, omitted parameters, explicit zeros and empty strings in numeric and financial calculations. |
| [logical_arrays.tsv](logical_arrays.tsv) | 172 | AND, OR, XOR and NOT with arrays, ranges, empty cells and errors. |
| [inspection_arrays.tsv](inspection_arrays.tsv) | 396 | N, TYPE, ERROR.TYPE and parity tests with scalar and array arguments. |
| [reference_arrays.tsv](reference_arrays.tsv) | 333 | Reference identity through IF, CHOOSE and LET, formula inspection, CELL and ADDRESS. |
| [fault_literals.tsv](fault_literals.tsv) | 63 | Literal Excel errors in text conversion, fallback and inspection functions. |
| [selected_ranges.tsv](selected_ranges.tsv) | 139 | IF, CHOOSE and LET in reference operators, conditional totals, lookups and subtotals. |
| [engineering_arrays.tsv](engineering_arrays.tsv) | 598 | Engineering, complex and radix functions with mixed ranges and computed array arguments. |
| [draw_arrays.tsv](draw_arrays.tsv) | 256 | RANDARRAY and RANDBETWEEN with deterministic bounds, shapes and error checks. |
| [series_arrays.tsv](series_arrays.tsv) | 475 | SERIESSUM, SUMPRODUCT, SUMX functions and sparse rows or columns. |
| [sequence_arrays.tsv](sequence_arrays.tsv) | 148 | SEQUENCE argument shapes, omitted values, array inputs and zero-length results. |
| [value_arrays.tsv](value_arrays.tsv) | 498 | Format flags, local hyperlinks, INFO, PERCENTOF and single-cell matrix results. |
| [classic_lookup.tsv](classic_lookup.tsv) | 1,199 | Exact and approximate MATCH, VLOOKUP and HLOOKUP across arrays, full axes and wildcard searches. |
| [modern_lookup.tsv](modern_lookup.tsv) | 987 | LOOKUP, XLOOKUP and XMATCH on full axes, mode arrays, errors, duplicate keys, fallbacks and wildcards. |
| [index_areas.tsv](index_areas.tsv) | 244 | INDEX area selectors, row and column arrays and reference behavior across unions. |
| [dynamic_arrays.tsv](dynamic_arrays.tsv) | 470 | OFFSET and INDIRECT arrays, INDEX projection and reference-sensitive value inspection. |
| [dynamic_criteria.tsv](dynamic_criteria.tsv) | 400 | Dynamic references in SUBTOTAL and criteria functions with hidden rows, full axes and LET scopes. |
| [sparse_expressions.tsv](sparse_expressions.tsv) | 192 | Full-column masks, weighted blank runs, SUMPRODUCT and last matching values. |
| [sparse_masks.tsv](sparse_masks.tsv) | 202 | Full-axis FILTER and lookup masks with matches at sheet boundaries. |
| [weighted_expressions.tsv](weighted_expressions.tsv) | 122 | Numeric aggregates and counts with mixed full-axis expressions and ordinary ranges. |
| [sparse_shapes.tsv](sparse_shapes.tsv) | 300 | Sparse row and column selection, stacking, TAKE, DROP and unique records across full axes. |
| [trim_references.tsv](trim_references.tsv) | 421 | Trim empty edges with TRIMRANGE and the leading, trailing and two-sided trim operators. |
| [implicit.tsv](implicit.tsv) | 445 | Implicit intersection of scalar, array and range expressions with @, including error precedence. |
| [reference_sets.tsv](reference_sets.tsv) | 706 | Space intersections and unions, including multi-area INDEX, CELL, SUBTOTAL and repeated references. |
| [function_values.tsv](function_values.tsv) | 167 | Higher-order functions, aliases, builtin parameters, partial application and lexical captures. |
| [lambda_arrays.tsv](lambda_arrays.tsv) | 1,433 | LAMBDA helper arrays, MAP, BYROW, BYCOL, SCAN, REDUCE, MAKEARRAY and indexed functions. |
| [function_transforms.tsv](function_transforms.tsv) | 821 | Function arrays and reference metadata through transforms and conditional expressions. |
| [shape_options.tsv](shape_options.tsv) | 1,239 | Array-valued control arguments, omissions and dynamic shape references. |
| [sort_options.tsv](sort_options.tsv) | 847 | SORT, SORTBY, CHOOSECOLS and CHOOSEROWS array controls. |
| [split_options.tsv](split_options.tsv) | 1,320 | TEXTSPLIT delimiters, padding and fallback expressions. |
| [cell_metadata.tsv](cell_metadata.tsv) | 102 | CELL metadata, array controls and default formats. |
| [date_masks.tsv](date_masks.tsv) | 563 | TEXT calendar dates, elapsed hours and minutes, fractional seconds and localized system date and time masks. |
| [number_masks.tsv](number_masks.tsv) | 730 | TEXT and numeric masks including currency, fractions, grouping, fill characters, conditional sections and engineering notation. |
| [standalone.tsv](standalone.tsv) | 85 | A single direct call per formula. Excel Formula2 supplied each expected value, using the top-left result for spilled arrays. |
| [coverage.tsv](coverage.tsv) | 7,113 | Seeded Python calculations and fixed expectations covering arithmetic, dates, text, arrays, lookups, aggregation and logical branches. |
| [statistics.tsv](statistics.tsv) | 116 | Python statistics, quantiles and rank calculations |
| [text.tsv](text.tsv) | 146 | Text, character encoding and number parsing |
| [math.tsv](math.tsv) | 370 | Arithmetic, rounding, combinatorics and trigonometry |
| [finance.tsv](finance.tsv) | 132 | Payments, cash flows, interest and depreciation |
| [radix.tsv](radix.tsv) | 237 | Radix examples |
| [complex.tsv](complex.tsv) | 228 | Complex examples |
| [finance_dates.tsv](finance_dates.tsv) | 140 | Finance dates examples |
| [complex_trig.tsv](complex_trig.tsv) | 120 | Complex trig examples |
| [date.tsv](date.tsv) | 276 | Date examples |
| [finance_bonds.tsv](finance_bonds.tsv) | 178 | Finance bonds examples |
| [special_math.tsv](special_math.tsv) | 142 | Special math examples |
| [descriptive.tsv](descriptive.tsv) | 91 | Descriptive examples |
| [finance_odd.tsv](finance_odd.tsv) | 46 | Finance odd examples |
| [finance_edges.tsv](finance_edges.tsv) | 1,717 | Excel results for odd coupons, YIELD, PRICE and DURATION edges, XIRR, XNPV, IRR, MIRR and RATE convergence and errors, AMORLINC, AMORDEGRC and depreciation, with 7 known differences |
| [euroconvert.tsv](euroconvert.tsv) | 138 | Excel with the EUROTOOL.XLAM add-in loaded, including precision, triangulation and argument errors |
| [service_arguments.tsv](service_arguments.tsv) | 48 | Excel argument errors for FIELDVALUE, STOCKHISTORY, WEBSERVICE, TRANSLATE, DETECTLANGUAGE, IMAGE and RTD that need no service response |
| [conversions.tsv](conversions.tsv) | 164 | Conversions examples |
| [regex.tsv](regex.tsv) | 32 | Regex examples |
| [database.tsv](database.tsv) | 164 | Database examples |
| [normal.tsv](normal.tsv) | 300 | Normal examples |
| [reshape.tsv](reshape.tsv) | 273 | Reshape examples |
| [errors.tsv](errors.tsv) | 15 | Errors examples |
| [matrix.tsv](matrix.tsv) | 340 | Matrix examples |
| [gamma_beta.tsv](gamma_beta.tsv) | 245 | Gamma beta examples |
| [aggregate_options.tsv](aggregate_options.tsv) | 167 | Aggregate options examples |
| [inference.tsv](inference.tsv) | 337 | Inference examples |
| [discrete.tsv](discrete.tsv) | 359 | Discrete examples |
| [xml.tsv](xml.tsv) | 55 | Xml examples |
| [grouped.tsv](grouped.tsv) | 80 | Grouped examples |
| [address.tsv](address.tsv) | 50 | Address examples |
| [choose.tsv](choose.tsv) | 25 | Choose examples |
| [pivot_lookup.tsv](pivot_lookup.tsv) | 3 | Pivot lookup examples |
| [lookup.tsv](lookup.tsv) | 86 | Lookup examples |
| [width.tsv](width.tsv) | 29 | Width examples |
| [lambda.tsv](lambda.tsv) | 37 | Lambda examples |
| [volatile.tsv](volatile.tsv) | 46 | Volatile examples |
| [ets.tsv](ets.tsv) | 289 | Ets examples |
| [cube.tsv](cube.tsv) | 7 | Cube examples |

All fixtures use A1:D5 from [formula_fixtures.blood](../src/formula_fixtures.blood). The independent fixture adds ascending keys 1, 4, 7, 10 and their tenfold values in I1:J4 and K1:N2. Cases vary range boundaries, criteria, wildcard patterns, text positions, conditional branches, rounding, dates and lookups. Separate Blood tests exercise spills, grid operations and XLSX round trips.

### Reproduce the independent results

From the repository root with Node and npm installed, run the following commands. The reference engine is only a development dependency. The generator does not invoke Sheets or use its results.

```sh
tmp=$(mktemp -d)
npm install --prefix "$tmp" --ignore-scripts --no-audit --no-fund hyperformula@3.1.0
NODE_PATH="$tmp/node_modules" node scripts/reference.cjs
git diff -- tests/independent.tsv
blood test -k compatibility --show-output
```

[The generator](../scripts/reference.cjs) sets 15-digit precision and Excel’s 1900 date system. It calculates every `INT(n/3)` case with `Math.floor` because HyperFormula 3.1 truncated negative fractions toward zero in the comparison. It excludes formulas already in the Windows fixture.

Regenerate the statistics examples with `python3 scripts/statistics-cases.py`. Regenerate other descriptive statistics with `python3 scripts/descriptive-cases.py`. An optional third TSV field records a different Excel result. Sheets evaluates `MULTINOMIAL(4,6,8)` to 9189180. Excel returned 9189180.0000000186. Sheets evaluates the Bessel functions with the Numerical Recipes kernels that Excel uses, so `BESSELJ(0,0)` returns Excel's 1.00000000283141. At the exact median boundary for five fair trials, Sheets returns the smallest count with cumulative probability at least 0.5, which is 2. Excel returned 3 for both `BINOM.INV` and `CRITBINOM`. These three tests assert each application's own result and are excluded from the agreement count. The [financial edge fixture](finance_edges.tsv) records 7 more: 2 XIRR results where Excel's bisection stops one step later, 4 RATE results where Excel's Newton iteration stops at a different point near a zero rate or gives `#NUM!` after a distant first step, and 1 VDB fractional period with a factor of 1. For a long first period, ODDFPRICE and ODDFYIELD count each full quasi-coupon period as one in the first coupon, but the accrued interest divides the days of every quasi-coupon period before settlement by its normal length, as Excel does under basis 2 and 3. IRR retries from Excel's default 10% guess when the supplied guess diverges, VDB follows Excel's switching algorithm, and AMORLINC and AMORDEGRC with basis 1 divide by the length of the purchase year. XIRR bisects between zero and the guess (doubling a positive guess until the sign changes) and returns the midpoint once the bracket is narrower than 1.5e-8, which reproduces Excel's dyadic results when a bracket exists. A positive guess below 100% then tries brackets from its negation toward -100%, and a negative guess only brackets between itself and zero. Newton's method is kept for roots below those brackets, and any other miss returns `#NUM!`, as Excel does. RATE stops after 140 Newton steps, which matches Excel's `#NUM!` for distant guesses and 1,500-period loans. Some Bessel comparisons explicitly round to five places. The undocumented `WEEKNUM` mode 22 returned different answers across Excel sessions and is excluded. Sheets treats it as unsupported.

Regenerate the third fixture with `python3 scripts/coverage.py`. The generator excludes duplicates in the other fixtures. See [function coverage](functions.md) for the dispatcher and the number of distinct fixture formulas that call each function.

### Check the native executables

Run `dist/Sheets.app/Contents/MacOS/BloodySheets --verify-formulas` from the repository root. To check a staged Windows executable, run `python3 scripts/verify-native.py "$(git config sheets.excelHost)" Preview0247.exe` with the staged filename under BloodyOfficeBench. The script checks its SHA-256 against dist/Sheets.exe, runs the manifest in a temporary directory and removes the fixtures on exit.

### Verify all fixtures in Microsoft Excel

In the last full `verify-excel.sh` run (1 January 2027, Excel for Windows build 20729), desktop Excel returned the recorded result for all 35,918 formulas in 97 fixtures. In 10 of them the fixture records Excel's result because Sheets differs; Excel confirmed those values too. The runner starts a fresh Excel for every 12 fixtures (`EXCEL_BATCH`), because one long session stalled after about 50, streams each fixture's result as it finishes, and accepts `EXCEL_FIXTURES=a,b` for a subset. The check covers formula outputs. The [native-only list](native-only.txt) records fixtures that run in both Sheets executables and are excluded from these Excel totals. The Excel runner opens EUROTOOL.XLAM from Excel's library folder for the [EUROCONVERT examples](euroconvert.tsv). The list includes four [FORMATNUMBER value tests](preferred.tsv) because the lab returns `#NAME?` for this function. Japanese width conversion is checked locally. The US Excel checks use the lab’s language settings. Random functions are tested for shape, bounds and integer behavior. The [inventory](functions.md) counts each function or method separately and distinguishes native from Excel comparisons. The TODAY case checks for a whole date serial after 2020. These comparisons do not test every argument combination or Excel’s rendering of exported workbooks.

Run `./scripts/verify-excel.sh` from the repository root to run the local Blood checks and all fixtures in desktop Excel over SSH. The runner needs Python 3, an online Windows host with activated Excel, and a trusted SSH connection with key authentication. Configure each clone once with `git config --local sheets.excelHost user@host` or set `EXCEL_SSH_HOST` for one run. Do not commit the host or credentials.

VBA object model fixtures live in `tests/vba_excel/`. Each `Function CheckNNN` in `Cases.bas` runs on a fresh one-sheet workbook and returns text built with the `Describe.bas` helpers. `python3 scripts/verify-vba-excel.py` runs every case in desktop Excel on the same host (the Windows lab must allow "Trust access to the VBA project object model") and compares the answers with `expected.tsv`; `--write` records them. The native test `VBA Excel fixtures match desktop Excel` replays the same cases through the interpreter. Cases that still differ are listed with a reason in `native-gaps.txt`, and the test fails if one of them starts matching.

The runner streams the verification script and test inputs to Windows PowerShell in memory, checks that `SUM(SEQUENCE(3))` returns 6, and evaluates each formula in G1 using Range.Formula2. It reports mismatches and closes its workbook without saving. A failed connection, timeout or failed calculation is not a passing run. Office prompts or updates may require opening Excel interactively. On the Windows host itself, run `./scripts/verify-excel.ps1` from a trusted checkout to check the fixtures directly.

### Compare the fixtures with LibreOffice Calc

Run `./scripts/verify-libreoffice.sh` to count how many of the Excel-verified formulas LibreOffice Calc computes the same way. It uses the same SSH host and fixture list as `verify-excel.sh` and pipes `scripts/verify-libreoffice.py` into LibreOffice's own Python on the lab (found through the registry, or set `LIBREOFFICE_PROGRAM` to the folder holding its `python.exe`). `--local` uses a local `soffice` instead. The runner starts a private headless soffice with a temporary profile and closes only that process. It builds the same sheet as the Excel runner, enters each formula in G1, runs a hard recalculation with `calculateAll()` and compares the result with the fixture's Excel value, using the same 1e-9 tolerance and exact text and error codes. By default it parses formulas as LibreOffice reads them from an Excel workbook, adding the `_xlfn.` prefixes Excel writes, and gives the document the settings LibreOffice applies to an imported Excel file (case-insensitive criteria, whole-cell matching, wildcards). It also enters each formula as a one-cell array formula, so arrays are evaluated as in Formula2 and G1 keeps the top-left value. `LIBREOFFICE_GRAMMAR=english` parses Calc's English function names with Excel separators instead, and `LIBREOFFICE_ENTRY=cell` enters ordinary cell formulas. LibreOffice shows some errors as `Err:5xx`; these count as differences.

The run prints each fixture's matched count, every differing formula with the expected and LibreOffice values, and an overall total. `LIBREOFFICE_REPORT=file` also writes the differences as TSV. Differences do not fail the run; it exits nonzero only when LibreOffice cannot be started or driven, or a batch times out. `LIBREOFFICE_FIXTURES=a,b`, `LIBREOFFICE_BATCH` (12 fixtures per soffice) and `LIBREOFFICE_TIMEOUT` (seconds per batch) work like their `EXCEL_` counterparts. A formula that runs past `LIBREOFFICE_CASE_TIMEOUT` seconds (60), or that crashes soffice, is recorded as a difference and the runner starts a fresh soffice for the rest of the batch.

On 2 January 2027 LibreOffice 26.8.4 on the Windows lab matched 14,526 of the 35,918 Excel-verified formulas (40.44%) in 97 fixtures; `independent` and `pivot_lookup` matched completely. Most array fixtures wrap each result in ARRAYTOTEXT, which LibreOffice does not have, so they score near zero. Leaving out the 18,264 formulas that use ARRAYTOTEXT, LibreOffice matched 13,781 of 17,654 (78.06%). Most other differences are functions LibreOffice lacks (`#NAME?`, such as XMATCH, TEXTSPLIT options and CELL("format")) and its `Err:5xx` codes where Excel gives `#VALUE!` or `#N/A`. One XMATCH over a whole row ran past a minute, and TEXTSPLIT with a pad argument crashed soffice four times.

The synthetic examples adapt techniques from [Microsoft SUMPRODUCT](https://support.microsoft.com/en-us/excel/functions/sumproduct-function), [Excel operator precedence](https://support.microsoft.com/en-us/excel/the-order-in-which-excel-performs-operations-in-formulas), [Exceljet multiple criteria](https://exceljet.net/formulas/count-rows-with-multiple-or-criteria), [INDEX and MATCH](https://exceljet.net/formulas/index-and-match-two-column-lookup) and [dynamic arrays](https://exceljet.net/articles/new-excel-functions).

### Verify macro-enabled workbooks

Run `python3 scripts/verify-xlsm.py` to check VBA preservation in desktop Excel. It uses the same SSH host as the other checks. [Fixture.xlsm](xlsm/Fixture.xlsm) comes from Excel itself: `--regenerate` has Excel build it again from the source in [verify-xlsm.ps1](../scripts/verify-xlsm.ps1). That source is a standard module, a class, a UserForm, and code in the ThisWorkbook and Sheet1 modules. Excel saves it with personal information removed. Sheets opens the fixture, edits a cell and saves it as .xlsm. It rebuilds the project with new Module1 text, including accented characters, and saves a macro-free .xlsx copy. Excel opens all three files with macros enabled, for this fixture only, and checks that none needs repair. Through VBProject it compares the module source and the component types. It runs macros in the standard module, the class and both document modules. For the .xlsx copy it confirms that no project remains. Without the SSH step, `blood test -k "Excel xlsm round trip"` runs the Sheets side against the checked-in fixture.

### Verify recorded macros

The Blood test `Excel recorder round trip` ([macro_record_round_trip_tests.blood](../src/macro_record_round_trip_tests.blood)) records one macro on a fresh one-sheet book. It types values and formulas with relative and absolute references, and uses Use Relative References for a few steps. It sets bold, fill, italic, underline, strikethrough, font name, size and colour, Automatic colour, number format, alignment and borders (Thick Box, All, Double Bottom, None). It clears a range, sets a column width and a row height, inserts a row and a column, and deletes a whole row and a whole column. It adds a sheet, renames both sheets and switches between them. Then Insert Sheet adds a third sheet before the first, where it types a small list and runs Replace All, Merge & Center, Sort A to Z on the list, Filter with a criterion, a fill handle drag, and Copy with Paste Special values. The test writes down the state the book ends in: the active sheet and selection, custom widths and heights, merged areas, the worksheet filter's range and the rows it hides, and each cell's value, formula and formatting in A1:J14 of every sheet. Cells a merge covers are left out, since Excel centres every cell of a Merge & Center and Sheets only the first. Sheets' VBA interpreter then runs the recorded module on a fresh book, and the test fails unless it reaches the same state. With `SHEETS_PROBE_OUT=dir`, the test writes the module to `dir/Recorder.bas` and the state to `dir/expected.txt`.

`./scripts/verify-recorder.sh` runs that test, then sends both files to the Windows lab (the same SSH host as above). [verify-recorder.ps1](../scripts/verify-recorder.ps1) starts its own hidden Excel and adds the module to a new one-sheet workbook through VBProject, so the lab must allow "Trust access to the VBA project object model". It runs the Sub with Application.Run, writes Excel's state in the same format and prints each line or cell field that differs. The check fails if any differ or if the macro does not run. Only the Excel it started is closed. `SHEETS_KEEP_WORK=dir` keeps the module, the expected state and Excel's state (`excel.txt`). On 2 January 2027 Excel 16 (build 20729) ran the wider recorded macro (sheets, Replace, Merge & Center, sort, AutoFilter, AutoFill and Paste Special added) and matched all 53 state lines. The run before the fix found that Sheets kept both lines on an edge shared by two cells; Excel keeps the last one drawn, and now Sheets does too. On 2 January 2027, after Record Macro started writing Excel's With blocks, the check failed on the edge between the Thick Box row and the All Borders rows below it: Excel keeps one line on an edge two cells share, the last one drawn, and Sheets kept both. Sheets now clears a neighbour's facing edge when a border is drawn or cleared next to it. The check has not been run since the list steps were added. Excel also grew four rows from 15 to 15.75 pt to fit thick or double top or bottom borders; Sheets keeps the standard height, and the script prints those rows as `KNOWN` instead of failing. Heights Excel gives a row when a value is typed are ignored too, since they are not recorded RowHeights.

### Excel 97-2003 workbooks

The .xls fixtures in [xls/](xls/) are built by hand with `python3 scripts/xls-fixtures.py tests/xls`, a BIFF8 and compound file writer that shares no code with Sheets. The exception is ExcelFunctions.xls, which desktop Excel 16 saved with IFERROR, SUMIFS, EOMONTH, CONCAT and AVERAGEIF. Its WRITEACCESS user name was replaced with "Sheets" and its summary information streams were dropped. They cover values, shared strings split across CONTINUE records, shared and array formulas, 3D and add-in references, defined names, fonts, fills, borders, palette colours, sizes, merges, the 1904 date system, a hidden sheet, a VBA project stub, an encrypted file and an Excel 5.0 file. `blood test -k xls` opens them, saves them again and compares every cell and format. Run `./scripts/verify-workbook.sh --xls` to have desktop Excel open the .xls that Sheets writes, check that it needs no repair, recalculate and compare results, names and formatting, then save it as .xls for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) opened it without repair and matched the results, names and formatting, in both the Sheets file and Excel's own .xls save, and Sheets read the save back.

### VBA interpreter conformance

Each `tests/vba_run/*.bas` fixture holds `Case_<Name>` functions. `python3 scripts/verify-vba-run.py [names]` runs them in desktop Excel over the same SSH host and writes `<name>.tsv` with each result as `TypeName:Text` or `Error N: description`. Class modules (`*.cls`) and `support_*.bas` are imported alongside every fixture. Each fixture gets its own Excel instance, closed without saving, and the script deletes its temporary files. `--check` compares instead of writing. `scripts/vba-operator-cases.py` generates the two operator fixtures. `blood test -k "VBA conformance" --show-output` runs the same cases in the interpreter and fails on any difference not listed with a reason in [known-gaps.txt](vba_run/known-gaps.txt). `blood bench -k vba_hot` times the interpreter's hot loop.

### Verify exported workbooks

Run `./scripts/verify-workbook.sh --fonts` to check typefaces, emphasis, colors, shared styles and permissions. Run `./scripts/verify-workbook.sh --slicers` to change a multi-selection in desktop Excel and check totals and GETPIVOTDATA after reopening. Run `./scripts/verify-workbook.sh --slicers2` for the slicer and timeline fixture Sheets filters (Region shared by two PivotTables, Product on one, a table slicer and a timeline): Excel must open it without repair and report four `SlicerCaches`, each cache's `PivotTables.Count` or `ListObject`, the `SlicerItems` Selected states, both PivotTable totals, the `TimelineState` start and end dates and two visible table rows, then clear Product and save a copy that Sheets reads back. This probe has not been run yet.

Run `./scripts/verify-workbook.sh --tabs` to check hidden worksheets, the active tab, renamed sources, worksheet formulas, table references and report links in Excel.

Run `./scripts/verify-workbook.sh --themes` to have desktop Excel open a workbook that Sheets switched to the Facet theme with the Office 2007 - 2010 effects, check the theme's accent and dark colours, its heading and body fonts and a fill bound to Accent 1 at Lighter 40%, then save it for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) read the Facet colours and fonts and the Accent 1 fill in both copies, and Sheets read the saved copy back.

Run `./scripts/verify-workbook.sh --sheet-views` to have desktop Excel open a workbook with a sheet view that Sheets saved: View1 sorts Amount descending and filters Stage to Open. The runner reads `Worksheet.NamedSheetViews`, checks that Default keeps the written row order with no Stage filter, activates View1 and checks its filter, row order and hidden row, then saves the workbook for Sheets to read back. Desktop Excel may only offer sheet views for files stored in OneDrive or SharePoint, so the COM calls can fail on a local file. On 2 January 2027 Excel 16 (build 20729) read the Default order and filter and found View1 by name, kept it through its save, and Sheets read the saved copy back. Activating View1 failed with 0x80070BE0, as Excel allows only in a co-authored file, so the runner prints that as `KNOWN` and skips the View1 sort and filter checks.

Run `./scripts/verify-workbook.sh --break-preview` to have desktop Excel open a workbook Sheets saved with Budget in Page Break Preview (and a manual break above row 4), Notes in Page Layout view and Other in Normal view. The runner activates each sheet, checks `Window.View` (2, 3 and 1) and the first horizontal page break, then saves the workbook for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) reported views 2, 3 and 1 and the first horizontal break at row 4, in both copies, and Sheets read the save back.

Run `./scripts/verify-workbook.sh --windows` to have desktop Excel open a workbook Sheets saved with three windows: 1 on Budget, 2 on Notes at 150% without gridlines, and 3 on Budget, hidden. The runner checks `Workbook.Windows.Count`, and for each window (by `WindowNumber`) its active sheet, `Visible`, `Zoom` and gridlines, then saves the workbook for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) opened the three windows with the expected sheets, visibility, zoom and gridlines, saved them, and Sheets read the saved copy back.

Run `./scripts/verify-workbook.sh --split` to have desktop Excel open a workbook Sheets saved with View → Split at C6 (five rows above the bar, two columns left of it) at 85% zoom, beside a sheet with Freeze Panes. The runner (`scripts/verify-split.ps1`) starts its own Excel with `New-Object -ComObject Excel.Application`, reads `Split`, `SplitRow`, `SplitColumn`, `FreezePanes`, `Panes.Count` and `Zoom` from the split sheet's window, saves a copy, checks the copy the same way, quits only that Excel, and Sheets reads the saved copy back. On 2 January 2027 Excel 16 (build 20729) reported Split True, SplitRow 5, SplitColumn 2, FreezePanes False, 4 panes and zoom 85 in both copies, and Sheets read the copy back. The first run found SplitRow 6: Excel measures `xSplit` and `ySplit` on screen at the sheet's zoom, so Sheets now scales them by the zoom when it saves and reads. Sheets writes xSplit and ySplit in twips including Excel's default heading sizes (375 and 300 twips) and its default row height and column width, so the bars fall on the same row and column edges in Excel; the probe is what will confirm those sizes.

Run `./scripts/verify-workbook.sh --xlam` to have desktop Excel open an Excel add-in that Sheets saved with Save As `.xlam`. The probe test writes a one-sheet add-in whose SheetsProbe module has two worksheet functions, SheetsDouble and SheetsRate (which reads the add-in's own sheet). [verify-xlam.ps1](../scripts/verify-xlam.ps1) starts its own hidden Excel with `New-Object -ComObject Excel.Application`, the only Excel it quits. It opens the file with `Workbooks.Open` and checks `Workbook.IsAddin` and `FileFormat` 55. It lists the VBA modules, which needs "Trust access to the VBA project object model" (enabled on the lab). It calls `Application.Run("'SheetsProbe.xlam'!SheetsDouble", 21)` and puts `=SheetsDouble(21)+SheetsRate()` in a new workbook, expecting 42 and 42.25. It saves a copy of the add-in for Sheets to read back as an add-in, install and calculate. The add-in's code has to run, so the runner sets `AutomationSecurity` to 1 (low) instead of the 3 the other runners use. The file is the one the probe test just wrote from fixed source in this repository, opened from a fresh temporary folder, with events off. On 2 January 2027 Excel 16 (build 20729) opened it as an add-in, ran SheetsDouble(21) through Application.Run (42) and =SheetsDouble(21)+SheetsRate() in a new workbook (42.25), and saved a copy. Sheets could not read that copy at first: Excel ended a compressed module chunk with a flag byte and no tokens, which MS-OVBA allows and Sheets had refused. Sheets now reads it.

Run `./scripts/verify-workbook.sh --activex` to have desktop Excel open a workbook Sheets saved with two ActiveX controls made through Developer > Insert > ActiveX Controls: CommandButton1 captioned Run Report, and CheckBox1 captioned Ship, linked to $D$2 and checked. [verify-activex.ps1](../scripts/verify-activex.ps1) starts its own hidden Excel with `New-Object -ComObject Excel.Application`, the only Excel it quits, with `AutomationSecurity` 3 and events off, so no code runs. It checks `OLEObjects.Count`, each control's `progID` (Forms.CommandButton.1 and Forms.CheckBox.1), its caption, the check box's `Value` and `LinkedCell` and the TRUE in D2, then saves the workbook for Sheets to read back the names, captions, link and value. On 2 January 2027 Excel 16 (build 20729) opened the file without repair and listed both controls by name, but did not load them: this Microsoft 365 blocks ActiveX controls by default (it also refused to insert new ones with "Cannot insert object"), so their progID, caption and linked cell read as empty and the runner prints `KNOWN`. Excel kept both controls, their activeX parts and the linked cell $D$2 in the copy it saved, in its own order, and Sheets read that copy back with the captions and the CheckBox value.

Run `./scripts/verify-workbook.sh --cse` to have desktop Excel open a workbook with four legacy array formulas entered in Sheets with Ctrl+Shift+Enter: C1:D3 `{=A1:A3*{1,10}}`, F1:F4 `{=A1:A3*2}` (F4, past the result, is #N/A), H1:I2 `{=SUM(A1:A3)}` (one value in every cell) and the one-cell K1 `{=SUM(A1:A3*A1:A3)}`. Sheets saves each as `<f t="array" ref="...">` on the top-left cell with a cached value in every cell. [verify-array-formulas.ps1](../scripts/verify-array-formulas.ps1) starts its own hidden Excel with `New-Object -ComObject Excel.Application`, the only Excel it quits. For each cell it reads `HasArray`, `CurrentArray.Address` and `FormulaArray`, recalculates and compares the values with Sheets', checks that Excel refuses to change part of an array, then saves a copy for Sheets to read back the ranges and values. On 2 January 2027 Excel 16 (build 20729) read every array's range, formula and values as Sheets wrote them, in both copies. Writing to part of an array left the value and the array unchanged: with alerts off, Excel ignores the write instead of raising an error, so the runner checks the cell afterwards.

Run `./scripts/verify-workbook.sh --wordart` to have desktop Excel open a workbook Sheets saved with a WordArt text box (style 1, Fill: Black with a shadow, reading Quarterly) and an Insert > Equation text box holding the Pythagorean Theorem. The runner checks `Shapes.Count`, the WordArt's `TextFrame2` text, fill colour, shadow and size, and that the equation's text still holds its math, then saves the workbook for Sheets to read back the WordArt effects and the equation's linear format. On 2 January 2027 Excel 16 (build 20729) opened both shapes without repair, read the WordArt text and its shadow and size and the equation text (math italic letters), saved them, and Sheets read the saved copy back.

Run `./scripts/verify-workbook.sh --smartart` to have desktop Excel open a workbook Sheets saved with an Insert > Icons star (an SVG picture with its PNG fallback) and an Insert > SmartArt Basic Process graphic whose nodes read Plan, Build and Ship. [verify-smartart.ps1](../scripts/verify-smartart.ps1) starts its own hidden Excel with `New-Object -ComObject Excel.Application`, the only Excel it quits. It checks `Shapes.Count`, that the icon's `Shape.Type` is 28 (msoGraphic), and that the graphic has `HasSmartArt`, the process1 layout and the three nodes' text in `SmartArt.AllNodes`, then saves the workbook for Sheets to read back the icon's SVG and the SmartArt nodes and drawing cache. On 2 January 2027 Excel 16 (build 20729) read the icon as msoGraphic and the Basic Process graphic as SmartArt (layout process1#1) with the nodes Plan, Build and Ship, in both copies, and Sheets read the saved copy back.

Run `./scripts/verify-workbook.sh --protection` to have desktop Excel open a workbook whose structure Sheets protected with the password s3cret (SHA-512 with a random salt and 100,000 spins). The runner checks `Workbook.ProtectStructure`, that adding a sheet fails, that `Unprotect` refuses S3cret and accepts s3cret, then protects it again and saves it for Sheets to read back and check the password. On 2 January 2027 Excel 16 (build 20729) passed every check (structure lock, wrong password refused, s3cret accepted, D2 320) in both copies, and Sheets read the save back.

Run `./scripts/verify-workbook.sh --table-shift` to have desktop Excel open a workbook where Sheets' Insert Cells moved the Orders table down a row, added a table row and added a Column1 field. The runner checks the workbook opens without repair, the table's range (B4:F10), autofilter, column names, calculated column and the Report sheet's structured reference formulas and values. It then runs Excel's own Insert and Delete Cells on a fresh table for 18 cases (moves, new rows and columns, deleted rows and columns, the totals row, and the shifts Sheets refuses) and fails if any result differs from Sheets' range, column names or totals row (`ShowTotals`). On 2 January 2027 the runner (Excel 16, build 20729) found two differences, and the other 15 cases matched: Delete Cells (shift up) over every data row of B3:E7 gave B3:E4, with one empty data row, and Delete Cells (shift up) on the totals row of B3:E8 gave B3:E7 with the totals row removed. Sheets refused both and now matches them. That run did not report `ShowTotals`, and its every-data-row case had no totals row. A rerun added an 18th case, the same delete on B3:E8 with a totals row: Excel gave B3:E5 with the totals row kept (header, one empty data row, totals), the other 17 matched, and Sheets now matches it too. The two every-data-row cases also put `below` in B10 and check where it lands. The rerun on 2 January 2027 found that Excel moves it to B7 without a totals row (up three: four rows deleted, one kept) but to B8 with one: the totals row moves up three rows, from row 8 to row 5, and the cells under the table only two, so row 6 is left blank under the table. Sheets moved it to B7 in both; it now inserts that blank row in the same undo step and matches. References into the deleted rows are not compared. A final run that day matched all 18 cases, and Sheets read back the copy Excel saved (Excel writes the calculated column as `Orders[[#This Row],[Units]]`).

Run `./scripts/verify-workbook.sh --clear-rules` to have desktop Excel open a workbook where Sheets' Clear Formats took cells off an x14 data bar and icon set and off its own greater-than, color scale and formula rules. The runner checks each rule's Applies To range (for example D1:D4,D6:D10) and the displayed fills, saves the workbook and checks it again, and Sheets reads the saved file back. On 2 January 2027 Excel 16 (build 20729) read the trimmed ranges and fills in both copies, and Sheets read back the copy Excel saved; Excel saves the x14 blocks in its own order.

Run `./scripts/verify-workbook.sh --pivots` to refresh six layouts in desktop Excel, check grouped values, weighted averages and four multi-field GETPIVOTDATA lookups, then save, reopen and reimport the results in Sheets.

Run `./scripts/verify-workbook.sh` with the same SSH configuration. It generates a synthetic workbook in a temporary directory and sends only that workbook to the lab. Excel opens the file with macros and events disabled, recalculates the formulas, refreshes the native PivotTable and checks all three bar chart values. The runner also checks 14 modern formulas on the first sheet, including LET, XLOOKUP, MINIFS and TEXTJOIN, before and after Excel saves the file. Excel also checks that SEQUENCE and SORT produce live two-column spills and that SUM(J1#) totals the spilled range. Sheets then imports the saved copy and checks the same results. Changing B2 from 12 to 20 and back must move the PivotTable and both SUM results from 37 to 45 and back.

The check also inspects the table and named range, bold text, alignment, borders, number format, conditional color changes, merged cells and freeze panes. Excel saves a new XLSX, closes it and repeats the checks on the reopened copy. Sheets imports that copy and tests changing and removing formatting. This verifies Excel objects and computed values. It does not compare screenshots or exercise the Sheets ribbon.

The extended workbook also tests the slicer by excluding East and checking the remaining total of 20, two pivot averages, four additional chart types, calculated columns, totals, validation, protection, a color scale, data bars, icons and an expression rule.

### Public workbook corpus

Run `python3 scripts/check-corpus.py --samples` for ten pinned [Microsoft Power BI workbooks](https://github.com/microsoft/powerbi-desktop-samples/tree/6f90467ca56e9e9eee26d9413496ac3caafcc98e) and the [Microsoft Financial Sample](https://learn.microsoft.com/en-us/power-bi/create-reports/sample-financial-download). The runner checks each download against [the manifest](corpus.tsv). It verifies unchanged saves byte for byte, adds a worksheet, reopens it and checks original cell contents and unrelated archive parts.

Add `--excel` after `--samples` to send edited public samples to the lab. Excel opens them with events, macros and link updates disabled, saves copies, reopens them and checks sheet counts and the added formula. This checks package integrity. It does not refresh queries or verify every chart, formula or data model.

To check a local directory offline, run `python3 scripts/check-corpus.py /path/to/workbooks`. Local user workbooks stay on the machine.


### Power Query workbooks

[sales.xlsx](power_query/sales.xlsx) holds three Get & Transform queries: a grouped summary of the Orders table, a connection-only lookup and a merged report. `python3 scripts/power-query-fixtures.py tests/power_query` regenerates it. The generator writes the parts in the layout Excel uses (a DataMashup custom XML part, connections, query tables and the tables bound to them). It also computes the cached results in Python. Desktop Excel has not opened, refreshed or saved this fixture yet, so it is still unverified. `blood test -k "Power Query"` checks that Sheets shows the cached tables and keeps the query parts byte for byte when it saves edits. `blood test -k refresh` re-runs the queries in the Sheets M evaluator and checks that the results match the cached tables. It also checks that growing a query table moves its name and that new columns get query table fields. Both sides of that comparison come from Sheets and the Python generator, not from Excel.

`./scripts/verify-power-query.sh` asks desktop Excel to read the fixture's three queries, refresh them and compare the results with the cached tables, then refresh again after editing an order to prove the queries ran. It has not passed yet. On the first try (Excel 16 build 20729, 2027-01-01) Excel read none of the queries, and Power Query could not save even a query Excel itself added through `Workbook.Queries.Add`: Windows data protection (DPAPI) answered "Access is denied" for the signed-in user, over SSH and in the desktop session. Power Query needs working DPAPI for the query permission binding, so fix that on the test machine before trusting a failure here.

## Additional numerical checks

Six separate analytic checks cover known numerical differences outside the main fixture count. Excel rounds STEYX to zero for two large trends with small residuals. Sheets computes the residuals directly. Excel returned #NUM! for two zero-rate loans over 720 and 1,000 periods where Sheets recovers zero. Two XIRR cases differ at a same-day cancellation and a one-year loss of exactly 50%. See the tests in [statistics](../src/statistics.blood) and [finance](../src/finance_extra.blood).

## Forecast comparison

The 289 [selected examples](ets.tsv) cover all four FORECAST.ETS functions. A separate benchmark covers two development sets of [94](ets_benchmark.tsv) and [100](ets_extended.tsv) forecasts. All 194 one-step results agreed within 1e-9.

The [240 multi-step examples](ets_validation.tsv) helped refine cycle detection and trend selection. These cover horizons of one, four and ten steps. Agreement improved from 225 to 238 within 1e-9, with a mean absolute difference of 0.018 and a maximum of 3.119. Both remaining differences involve automatic seasonality.

Each additional set contains 100 synthetic series with noise, trend changes and level shifts. The [mixed set](ets_holdout.tsv) uses automatic seasonality for half the forecasts and specified periods for the rest. Its horizons range from one to fifteen steps. We generated the [automatic set](ets_automatic.tsv) after freezing the spectral changes. All its forecasts use automatic seasonality, with horizons up to twenty steps. The same 22 series account for all three measures of disagreement in the automatic set.

| Set | Measurement | Agreed within 1e-9 | Mean absolute difference | Maximum difference |
|---|---|---:|---:|---:|
| Mixed | Forecast | 92/100 | 0.319 | 17.387 |
| Mixed | Confidence interval half-width | 92/100 | 0.279 | 9.732 |
| Mixed | Period in steps | 85/100 | 0.840 | 10 |
| Automatic | Forecast | 78/100 | 2.188 | 51.464 |
| Automatic | Confidence interval half-width | 78/100 | 2.100 | 46.822 |
| Automatic | Period in steps | 78/100 | 1.840 | 26 |

The benchmarks are separate from the primary comparison suite. Run `blood test -k "ETS forecast" --show-output` to report all results or `./scripts/verify-excel.sh --forecast` to also check the stored reference numbers in Windows Excel.

## Local data sources

The [entity method tests](entities_native.tsv) and [synthetic market history](prices.tsv) run in both Sheets executables. The seven [CUBE examples](cube.tsv) cover missing connections only. Successful table queries, ranks, changes to source values and workbook reopening are tested separately with the [local CUBE adapter](../docs/LOCAL_CUBES.md).

The [web](web.tsv), [image](images.tsv), [live feed](live.tsv), [registration](registered.tsv) and [language](language.tsv) fixtures are also native-only. These adapters use offline data or restricted math operations. Desktop Excel cannot reproduce the rest of them. Build 16.0.20729 returns `#NAME?` for FORMATNUMBER and ENTITY and rejects entity dot methods at formula entry. Excel accepts CALL and REGISTER.ID only in XLM macro sheets. RTD needs a registered COM server, so the lab returns `#N/A`. STOCKHISTORY returns `#CONNECT!`. WEBSERVICE returns live content that changes between runs. TRANSLATE, DETECTLANGUAGE and IMAGE stay `#BUSY!` under automation, and a loaded IMAGE reads back as an error code. The offline sample data these fixtures use does not exist in Excel. The [service argument fixture](service_arguments.tsv) covers the errors each of these functions returns before it needs a service.

### Defined names and constrained optimization

Run `./scripts/verify-workbook.sh --names` to compare 10 results in Excel before and after appending a value, then reopen the saved workbook in Excel and Sheets. These include named constants, formulas, OFFSET, INDEX, LET scope and LAMBDA.

`blood test -k "Bounded simplex"` compares 64 seeded models in [solver-models.txt](solver-models.txt) against independent SciPy HiGHS dual simplex results. The test compares objective and feasibility because optimal solutions need not be unique. The Excel Solver add-in is disabled on the lab machine.

The [integer models](solver-integer-models.txt) check another 64 mixed integer programs against SciPy HiGHS. Run `./scripts/verify-workbook.sh --what-if` to test Scenario Manager and three data table layouts through an Excel calculation, save and reopen cycle. Run `./scripts/verify-workbook.sh --stock-surface` to open the eight stock and surface chart types Sheets creates and check their types and series counts in Excel. Run `./scripts/verify-workbook.sh --chartex` to open seven Excel 2016 charts Sheets created (waterfall, histogram, Pareto, box and whisker, treemap, sunburst, funnel), check that Excel does not repair them and compare histogram bin edges and box quartiles with Sheets. Run `./scripts/verify-workbook.sh --filled-map` to open a filled map Sheets created (France, Germany and Japan with values, plus a name no outline matches), check that Excel opens it without repair, print what ChartObjects and Shapes expose (an unexposed region map type is reported as KNOWN, not a failure) and save a copy for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) opened it without repair and read one chart of type 140 (xlRegionMap) titled Sales, in both copies, and Sheets read the saved copy back. Run `./scripts/verify-workbook.sh --data-model` to open a workbook with a Data Model Sheets made (Sales and Regions tables, one relationship and a PivotTable of Region by Sum of Amount), check that Excel opens it without repair, report `Workbook.Model.ModelTables.Count` and `ModelRelationships`, compare the PivotTable's values with Sheets' totals and save a copy for Sheets to read back. On 2 January 2027 Excel 16 (build 20729) opened it without repair, in both copies, and showed (blank) 8, East 125, North 75, West 80 and a grand total of 288, the same as Sheets. It reported 0 model tables and 0 relationships: Excel ignores the Sheets extension and reads the PivotTable as a regular cache of the merged rows, as intended. Sheets read the saved copy back. The probe reads the PivotTable's laid-out rows, because GETPIVOTDATA through `Evaluate` gave #REF! there. Run `./scripts/verify-workbook.sh --date-groups` for grouped PivotTables and `./scripts/verify-workbook.sh --charts` for editable chart titles and legends.

Run `./scripts/verify-workbook.sh --print` for worksheet print settings including repeating rows and columns. Run `./scripts/verify-workbook.sh --external-cache` for a synthetic workbook with cached links, including static named references. The external link target is never opened by Sheets. Excel link updates are disabled for this test.

Run `./scripts/verify-workbook.sh --spans` to verify the 199 3D reference cases from [sheet-spans.txt](sheet-spans.txt) across four worksheets in desktop Excel. They are separate from the formula comparison totals above. The chart check also switches a horizontal bar chart to stacked columns and retargets an imported pie series, then checks the values, categories and source after Excel saves.

Run `./scripts/verify-workbook.sh --shared` to test shared-formula import and local changes. The first Excel pass creates shared groups. Sheets translates each member and saves its changes. Excel verifies 16 results and formula types again before Sheets checks the second saved package.

Run `./scripts/verify-workbook.sh --xlsb` to check Excel Binary Workbooks. Sheets writes a two-sheet .xlsb with 26 formulas, a workbook name, styles and a merge. Excel opens it without repair, checks 17 values before and after a full recalculation and six formulas, then saves it as .xlsb (FileFormat 50). Sheets reads Excel's file and compares every formula and result. `blood test -k xlsb` also opens [Fixture.xlsb](xlsb/Fixture.xlsb), which [make_fixture.py](xlsb/make_fixture.py) builds record by record with RK numbers, rich text, shared formulas, a hidden sheet and a built-in name. Regenerate it with `python3 tests/xlsb/make_fixture.py`.

The 40 arithmetic Paste Special examples are from Range.PasteSpecial in desktop Excel for Windows. The fixture covers addition, subtraction, multiplication and division with numeric, blank, text and formula inputs.

Run `./scripts/verify-workbook.sh --chart-groups` to check six chart types and 16 series in desktop Excel before and after a save. The probe also edits the linked cells and checks that the plots update. Use `--moves` to check worksheet ordering, 3D references and sheet identity against the [move cases](sheet-moves.txt).

Use `./scripts/verify-workbook.sh --sort` to compare eight three-key sorts with Excel, including the formulas in sorted rows. Use `--lines` to compare 96 [row and column changes](line-edits.tsv), scoped names and cross-sheet references.

Run `./scripts/verify-workbook.sh --table-lines` for 50 Excel table edits and 300 structured reference checks. The second pass verifies changes made in Sheets after Excel saved the workbook. Run `--trim` to compare trim operators and TRIMRANGE, including saved spill formulas.

Use `./scripts/verify-workbook.sh --range-filter` to check worksheet filters, visibility, reapplication and subtotals before and after clearing one column. Use `--filter-lines` for [26 filtered table edits](filter-lines.tsv) and `--implicit` for implicit intersection, edits and saved formulas.

Use `./scripts/verify-workbook.sh --comparisons` for wildcard and numeric filter criteria and `--ranking` for 32 Top and Bottom comparisons. The `--feature-lines` probe checks structural changes to print settings, panes, dimensions, validation and conditional formatting. The `--names` probe includes direct and mutual recursion.

Use `./scripts/verify-workbook.sh --elements` for axis titles, value gridlines and labels on six chart types. Use `--merge-lines` to check [24 merge and style cases](merge-lines.tsv). The named-formula probe also exercises lexical captures and returned functions.

Use `./scripts/verify-workbook.sh --order` to check insertions, deletions, name changes and order for 15 series in five charts, including source updates. Use `--line-defaults` for row and column styles, exceptions, lock state, hidden formulas and the last worksheet row and column. Native fixture runs clear old spill cells and shapes between formula replacements.

Run `./scripts/verify-workbook.sh --notes` to verify legacy cell notes and `--links` for internal links, web links, ScreenTips and formulas. Use `--multi-lines` for [36 bulk edits](multi-lines.tsv) and `--filter-area-lines` for [104 edits to filtered ranges](filter-area-lines.tsv).

Use `./scripts/verify-workbook.sh --note-lines` to check moved note text, authors and drawing positions. Use `--paste-validation` for 105 direct Paste Special comparisons and `--what-if-lines` for recalculation of three moved data tables and three scenarios after bulk edits.

Use `./scripts/verify-workbook.sh --cell-metadata` for CELL results after formatting and reopening. Use `--chart-source` for chart orientation, linked names and live source edits in six plots. Use `--paste-notes` for Paste Special, regular paste, links, tiled copy and cross-sheet Cut.

Run `./scripts/verify-workbook.sh --cut-names` for 17 moved references and seven definitions, `--cut-rules` for 88 cells with validation and conditional formats, and `--circles` for validation results and the 255-circle limit. Chart probes include `--bubble`, `--chart-type` and `--chart-3d`. They check a second edit after saving in Excel.

Use `./scripts/verify-workbook.sh --scoped-names` to compare local, workbook and qualified names before and after changing a source. Use `--number-masks` to check both displayed values and TEXT formulas. The `--series-style` test checks six plots and their colors. Use `--embedded-charts` to verify shapes and images beside two linked charts, and `--duplicate-chart` to check that copies can be edited independently. Use `--watches`, `--error-checking`, `--chart-position` and `--date-system` for workbook checks in Excel. Use `--outlines` for nested grouping, collapse and SUBTOTAL, `--delete-chart` for chart removal among other drawing objects and `--error-patterns` for 1,307 cells with four additional warning categories.

The calendar suite matched desktop Excel on all **2,344** cases, including all 150 monthly forecast probes. It combines 1,249 [1904 cases](date_system.txt) and 1,095 [1900 cases](legacy_finance.txt). These and the [846 General display checks](general_width.txt) run separately from the main formula comparisons. General width estimates use default font metrics.

The 653 [General input cases](general_entry.txt) compare type, value and mask separately from the formula totals. Use `--general-entry` for a workbook round trip. Use `--chart-labels` and `--trend-types` to check positions and curve settings after two edits. Use `--text-cells` and `--constant-cells` to verify literal strings, booleans and errors. The `--go-to-cells` and `--go-to-dependencies` probes cover 182 selections and 152 dependency cases. Use `--trendlines` and `--chart-bounds` to edit and reopen charts twice in desktop Excel. The `--go-to-special` probe compares 68 desktop Excel selections for data validation and conditional formatting.

## VBA library

[vba_library.tsv](vba_library.tsv) holds 1,717 VBA expressions for Format, FormatNumber and its variants, the date functions, byte strings and StrConv, financial functions and information functions, with the TypeName and text of the result that desktop Excel's VBA gave (or `Error n`). `scripts/verify-vba-library.py` regenerates it on the Windows lab over SSH (`--probe 'expr ;;; expr'` checks single expressions). `blood test -k "VBA library cases"` evaluates every case in the interpreter; [vba_library_gaps.txt](vba_library_gaps.txt) lists the cases that still differ and why, and any other difference fails the test.

Run `./scripts/verify-workbook.sh --native-pivots` to open an Excel-style PivotTable that Sheets refreshed and saved, check that Excel does not repair it, refresh it in Excel and compare totals and GETPIVOTDATA results. Run `--rule-imports` to compare Excel's displayed conditional fills (`DisplayFormat`) with what Sheets draws for between, text contains and a three-color scale. Neither has been run against Excel yet; see [workbook fidelity](../docs/FIDELITY.md).
