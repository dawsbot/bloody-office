# Windows profiling notes

Initial automation smoke test on Windows build 26300, Intel Core i7-8559U. These are single observations from a noninteractive session, unsuitable for release claims. Excel 16.0.20729.20116 used COM. LibreOffice 26.8.4.1 used UNO. Native Sheets used its own event loop. External automation overhead differs, especially during edits.

| Task, milliseconds | Sheets | Excel | Calc |
|---|---:|---:|---:|
| Read CSV | 21.9 | 578.4 | 577.5 |
| Open XLSX | 27.5 | 273.7 | 290.0 |
| Change A1 twenty times | 158.8 | 72.8 | 41.1 |
| Save XLSX | 27.4 | 141.9 | 265.8 |
| Export CSV | 3.1 | 104.6 | 73.6 |
| Reopen saved XLSX | 32.2 | 247.7 | 339.8 |

The headerless CRLF CSV has 100,000 rows with n, 2n, 3n starting at one. The workbook has 10,000 rows with n, 2, 3, =An*Bn+Cn and =Dn*2 where n denotes the row number. F1 contains =SUM(E1:E10000). Change A1 successively from 2 to 21. Check C100000 = 300000 in CSV, E10000 = 40006 in XLSX and F1 = 200080000 before edits and 200080080 after edits and reopening. All three passed these spot checks.

Sheets lagged during edits. Profile invalidation before optimizing. Validate full exported contents and measure startup, idle and peak memory, CPU and visible latency separately before publishing any comparison.

## Follow-up memory sample

One additional run in the same noninteractive Windows session. Main process working set in MiB, sampled roughly 500 ms after the blank workbook became available, then after import. Peak is the OS-reported process high-water mark. Excludes helper processes and GPU allocations. Startup endpoints differed, so no launch-time ranking is warranted.

| Working set | Sheets | Excel | Calc |
|---|---:|---:|---:|
| Blank | 47.1 | 175.8 | 144.4 |
| After CSV | 67.1 | 215.1 | 174.6 |
| After XLSX | 53.0 | 226.6 | 179.3 |
| Peak | 70.4 | 236.5 | 195.2 |
