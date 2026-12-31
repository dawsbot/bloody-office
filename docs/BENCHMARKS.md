# Sheets benchmarks

## macOS | Sheets vs Apple Numbers

Apple M5 Max, macOS 27.3.1. Native Sheets 0.2.3 ([61a02e8](https://github.com/dawsbot/bloody-office/commit/61a02e8)) and Apple Numbers 16.0. One warm-up per app, then five rounds, Sheets first in each. Each run used a fresh directory with copies of the same inputs. No cache flush. Times below are milliseconds. The README reports per-task medians.

| Stage | App | Run 1 | Run 2 | Run 3 | Run 4 | Run 5 |
|---:|---|---:|---:|---:|---:|---:|
| 5 | Sheets | 7.631 | 9.843 | 10.310 | 13.913 | 7.551 |
| 5 | Numbers | 770.224 | 750.919 | 772.054 | 762.715 | 753.563 |
| 6 | Sheets | 13.736 | 15.930 | 16.846 | 18.324 | 16.351 |
| 6 | Numbers | 1314.815 | 1256.120 | 1236.204 | 1236.232 | 1242.090 |
| 7 | Sheets | 92.512 | 93.778 | 89.268 | 88.674 | 86.560 |
| 7 | Numbers | 436.093 | 396.206 | 404.506 | 417.689 | 403.209 |
| 8 | Sheets | 11.581 | 11.359 | 11.385 | 11.606 | 11.470 |
| 8 | Numbers | 1776.394 | 1751.418 | 1752.766 | 1752.281 | 1755.408 |
| 9 | Sheets | 1.069 | 2.420 | 3.432 | 3.794 | 2.752 |
| 9 | Numbers | 606.327 | 607.722 | 608.602 | 608.719 | 605.967 |
| 10 | Sheets | 13.292 | 15.623 | 17.084 | 16.539 | 11.894 |
| 10 | Numbers | 1821.962 | 1808.454 | 1819.587 | 1808.916 | 1801.527 |

### What the clock measures

Sheets runs [the native profiler](../src/profile.blood) in a live window and times each operation internally. AppleScript controls Numbers. The timer uses system uptime around each open, export or batch of edits. Numbers imports and converts Excel workbooks and pays for Apple events. Each edit is a separate Apple event. Sheets edits and recalculates in a loop. **These numbers compare the two automated workflows.** They do not measure launch, time to first paint, typing latency or memory.

### Workloads and checks

1. **Stage 5** opens a headerless CRLF CSV of 100,000 rows containing n, 2n and 3n. Check C100000 = 300000.
2. **Stage 6** opens a 10,000-row XLSX with 20,001 formulas. Row n contains n, 2, 3, `=An*Bn+Cn` and `=Dn*2`, with n replaced by the row number. F1 contains `=SUM(E1:E10000)`. Check E10000 = 40006 and F1 = 200080000.
3. **Stage 7** writes 2 through 21 into A1, one value at a time. Check F1 = 200080080.
4. **Stages 8 and 9** write XLSX and CSV, respectively. Compare each exported CSV against the expected values of every row, ignoring line endings.
5. **Stage 10** reopens each app’s own XLSX export. Check E10000 = 40006 and F1 = 200080080. The exported workbooks can differ in size and structure.

All timed runs passed the checks. The XLSX checks sample cells and do not verify every formula or style.

**Run the profiler in a fresh scratch directory only.** Place `numbers.csv` and `model.xlsx` there. Launch the native Sheets executable with `--profile`. It overwrites `blood.xlsx`, `blood.csv`, `ready.txt` and the stage files, then quits. Each stage file contains elapsed nanoseconds and check values.

<details>
<summary>Numbers AppleScript for one run</summary>

Pass a fresh directory containing just the two input files as the first argument to `osascript numbers.applescript`. The script closes only the benchmark documents. Log lines contain stage, milliseconds and any check values.

```applescript
use framework "Foundation"
use scripting additions
on stamp()
    return (current application's NSProcessInfo's processInfo()'s systemUptime()) as real
end stamp
on run argv
    set base to item 1 of argv
    set inputCSV to POSIX file (base & "/numbers.csv")
    set model to POSIX file (base & "/model.xlsx")
    set outputX to POSIX file (base & "/apple.xlsx")
    set outputC to POSIX file (base & "/apple.csv")
    tell application id "com.apple.Numbers"
        with timeout of 90 seconds
            set t to my stamp()
            set d to open inputCSV
            set elapsed to (my stamp()) - t
            set checkVal to value of cell "C100000" of table 1 of sheet 1 of d
            log {5, elapsed * 1000, checkVal}
            close d saving no
            delay 0.25
            set t to my stamp()
            set d to open model
            set elapsed to (my stamp()) - t
            set grid to table 1 of sheet 1 of d
            log {6, elapsed * 1000, (get value of cell "E10000" of grid), (get value of cell "F1" of grid)}
            delay 0.25
            set t to my stamp()
            repeat with n from 2 to 21
                set value of cell "A1" of grid to (n as integer)
            end repeat
            set elapsed to (my stamp()) - t
            log {7, elapsed * 1000, (get value of cell "E10000" of grid), (get value of cell "F1" of grid)}
            delay 0.25
            set t to my stamp()
            export d to outputX as Microsoft Excel
            log {8, ((my stamp()) - t) * 1000}
            delay 0.25
            set t to my stamp()
            export d to outputC as CSV
            log {9, ((my stamp()) - t) * 1000}
            close d saving no
            delay 0.25
            set t to my stamp()
            set d to open outputX
            set elapsed to (my stamp()) - t
            set grid to table 1 of sheet 1 of d
            log {10, elapsed * 1000, (get value of cell "E10000" of grid), (get value of cell "F1" of grid)}
            close d saving no
        end timeout
    end tell
end run

```

</details>

## Windows | Invalid desktop run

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

### Withdrawn idle-memory comparison

The 47.1 MiB figure was total working set in the failed-window session. Three follow-up runs at three seconds showed a median 46.8 MiB working set and 27.7 MiB private working set. Neither measures memory with the spreadsheet visible. The remainder includes shareable pages. Private working set is different from total committed memory.

The profiler now checks for a live window before emitting readiness. On the lab PC the corrected build returned exit code 2 without touching the ready marker. Use a fresh scratch directory for every run.
