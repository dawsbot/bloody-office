# Formula compatibility

Run `blood test -k 'Excel compatibility' --show-output` from the repository root. The test compares 50 formulas against values evaluated with Microsoft Excel for Windows via Range.Formula2 in G1. Inputs in A1:D5 are listed in [compatibility_tests.blood](../src/compatibility_tests.blood). Numeric tolerance is 1e-9 absolute. Error codes must match exactly.

All 50 cases match, including three intentional Excel errors. The test requires every result to match the [saved Excel values](excel.tsv). These targeted cases cover array masks, criteria operators, wildcards, referenced criteria, rounding, nested logic, exact lookups, arrays inside scalar formulas and order statistics. They do not measure overall Excel compatibility or test spilling results into adjacent cells.

The synthetic examples adapt techniques from [Microsoft SUMPRODUCT](https://support.microsoft.com/en-us/excel/functions/sumproduct-function), [Excel operator precedence](https://support.microsoft.com/en-us/excel/the-order-in-which-excel-performs-operations-in-formulas), [Exceljet multiple criteria](https://exceljet.net/formulas/count-rows-with-multiple-or-criteria), [INDEX and MATCH](https://exceljet.net/formulas/index-and-match-two-column-lookup) and [dynamic arrays](https://exceljet.net/articles/new-excel-functions).
