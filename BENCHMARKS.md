# Windows profiling notes

**Correction.** The Windows SSH session could not create a Sheets window. A follow-up build checked the window handle and exited with code 2. The old event loop continued running file operations without rendering. These observations cannot establish desktop performance or memory savings. Repeat on an interactive desktop before comparing applications.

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

## Withdrawn idle-memory comparison

The 47.1 MiB figure was total working set in the failed-window session. Three follow-up runs at three seconds showed a median 46.8 MiB working set and 27.7 MiB private working set. Neither measures memory with the spreadsheet visible. The remainder includes shareable pages. Private working set is different from total committed memory.

The profiler now checks for a live window before emitting readiness. On the lab PC the corrected build returned exit code 2 without touching the ready marker. Use a fresh scratch directory for every run.
