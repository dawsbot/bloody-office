# Formula compatibility

Run `blood test -k compatibility --show-output` from the repository root. The two fixtures contain 768 distinct formulas. They compare scalar results with an absolute numeric tolerance of 1e-9 and exact text or error codes. These counts measure targeted examples, not the percentage of Excel functionality implemented.

| Fixture | Cases | Source of expected results |
|---|---:|---|
| [excel.tsv](excel.tsv) | 50 | Microsoft Excel for Windows using Range.Formula2 in G1, including three expected errors |
| [independent.tsv](independent.tsv) | 718 | HyperFormula 3.1.0 for 708 cases and JavaScript Math.floor for 10 INT cases. All 718 also matched Excel for Windows. |

Both use A1:D5 from [compatibility_tests.blood](../src/compatibility_tests.blood). The second set adds ascending keys 1, 4, 7, 10 and their tenfold values in I1:J4 and K1:N2. Cases vary range boundaries, criteria, wildcard patterns, text positions, conditional branches, rounding, dates and lookups. Separate Blood tests exercise spills, grid operations and XLSX round trips.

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

### Verify both fixtures in Microsoft Excel

On December 31, 2026, Sheets and Excel for Windows 16.0.20729.20116 both matched all 768 expected results. The check covers formula outputs. It does not test Excel’s rendering of exported workbooks.

Run `./scripts/verify-excel.sh` from the repository root to run the local Blood checks and both fixtures in desktop Excel over SSH. The runner needs Python 3, an online Windows host with activated Excel, and a trusted SSH connection with key authentication. Configure each clone once with `git config --local sheets.excelHost user@host` or set `EXCEL_SSH_HOST` for one run. Do not commit the host or credentials.

The runner streams the verification script and test inputs to Windows PowerShell in memory, checks that `SUM(SEQUENCE(3))` returns 6, and evaluates each formula in G1 using Range.Formula2. It reports mismatches and closes its workbook without saving. A failed connection, timeout or failed calculation is not a passing run. Office prompts or updates may require opening Excel interactively. On the Windows host itself, run `./scripts/verify-excel.ps1` from a trusted checkout to check the fixtures directly.

The synthetic examples adapt techniques from [Microsoft SUMPRODUCT](https://support.microsoft.com/en-us/excel/functions/sumproduct-function), [Excel operator precedence](https://support.microsoft.com/en-us/excel/the-order-in-which-excel-performs-operations-in-formulas), [Exceljet multiple criteria](https://exceljet.net/formulas/count-rows-with-multiple-or-criteria), [INDEX and MATCH](https://exceljet.net/formulas/index-and-match-two-column-lookup) and [dynamic arrays](https://exceljet.net/articles/new-excel-functions).
