# Formula compatibility

Run `blood test -k 'Excel compatibility' --show-output` from the repository root. The test compares 50 formulas against values evaluated with Microsoft Excel for Windows via Range.Formula2 in G1. Inputs in A1:D5 are listed in compatibility_tests.blood. Numeric tolerance is 1e-9 absolute. Error codes must match exactly.

32 of 50 matched, including three intentional Excel errors. Cases 7, 8, 10, 11, 12, 14, 33, 34 and 36 through 45 currently return #ERROR!. These cover additive and coerced array masks, criteria operators, wildcards, referenced criteria, rounding, nested logic, lookups, dynamic arrays and order statistics. These are targeted challenge cases, not a population estimate. The regression test rejects new mismatches and silent wrong values.

The synthetic examples adapt techniques from [Microsoft SUMPRODUCT](https://support.microsoft.com/en-us/excel/functions/sumproduct-function), [Excel operator precedence](https://support.microsoft.com/en-us/excel/the-order-in-which-excel-performs-operations-in-formulas), [Exceljet multiple criteria](https://exceljet.net/formulas/count-rows-with-multiple-or-criteria), [INDEX and MATCH](https://exceljet.net/formulas/index-and-match-two-column-lookup) and [dynamic arrays](https://exceljet.net/articles/new-excel-functions).
