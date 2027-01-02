# VBA runtime and regression results

This pass compares the optimized runtime at `dfab501` to the start of the branch work at `2eb5e99` and release `v0.2.118`. Measurements were taken on an Apple M5 Max and an Intel Core i7-8559U Windows lab machine. The runner compiles the VBA project before timing and starts each macro with fresh runtime state.

## Head-to-head with Excel

Both builds ran the same macros on Windows in Sheets, Excel, Excel, Sheets order. Each batch used two warmups and nine checked invocations. The numbers below are median milliseconds over 18 runs. See [individual timings](runtime-excel.csv), [macro sources](prepare.py) and [additional cases](extended.py). Excel 16.0 build 20729 includes a COM Application.Run call. Sheets uses an in-process call. The worksheet test compares a fresh in-memory page to an Excel workbook and excludes UI updates.

| Workload | Sheets ms | Excel ms |
|---|---:|---:|
| hot_loop | 0.003350 | 14.982900 |
| calls | 0.003400 | 3.354400 |
| arrays | 0.037650 | 1.770200 |
| strings | 0.196900 | 2.507400 |
| recursion | 0.005200 | 0.947350 |
| classes | 0.004350 | 1.457800 |
| dictionary | 0.983000 | 3.767550 |
| worksheet | 0.640050 | 47.899350 |
| variant | 0.308500 | 0.835450 |
| polynomial | 0.132850 | 0.692850 |
| byref | 0.244600 | 0.787200 |
| irregular | 0.204100 | 0.659100 |

Several results are only a few microseconds long. Small timing differences there are sensitive to timer resolution. The loop, calls and class tests contain affine arithmetic. Under exact integer bounds the engine replaces repeated additions with a closed-form sum. Recursion reuses pure results while charging the original logical calls and statements. The polynomial, Variant, ByRef and irregular-index tests exercise loops that still perform per-iteration work. These results do not estimate speed on arbitrary workbooks.

## Regression checks

Each change below is the median of four paired ratios with 36 timed invocations per build per platform. Negative percentages indicate less time. The failure threshold is a slowdown above 2%. The [branch comparison](runtime-branch.csv) and [release comparison](runtime-release.csv) use nanoseconds. The source repository advanced between the branch point and the release, so the branch comparison isolates this optimization pass more closely.

| Workload | Mac vs branch | Windows vs branch | Mac vs release | Windows vs release |
|---|---:|---:|---:|---:|
| hot_loop | -99.992% | -99.990% | -99.995% | -99.994% |
| calls | -99.981% | -99.979% | -99.986% | -99.983% |
| arrays | -98.353% | -98.376% | -99.047% | -99.192% |
| strings | -97.103% | -97.362% | -98.442% | -98.554% |
| recursion | -99.924% | -99.926% | -99.940% | -99.938% |
| classes | -99.961% | -99.944% | -99.963% | -99.958% |
| dictionary | -9.829% | -2.734% | -85.257% | -79.126% |
| worksheet | -28.513% | -17.445% | -73.406% | -70.391% |
| variant | -93.780% | -95.242% | -94.544% | -95.358% |
| polynomial | -93.426% | -95.317% | -94.318% | -95.757% |
| byref | -94.980% | -95.551% | -95.852% | -96.345% |
| irregular | -94.626% | -95.344% | -95.269% | -96.174% |

## Compilation and memory

On macOS, median project compilation time was 10.0 to 16.1 microseconds across these small inputs. A matching in-session lookup and return took 48 to 62 nanoseconds per iteration. These numbers exclude file I/O, runtime initialization and macro execution. Run `python3 benchmarks/vba/startup.py` to measure 31 samples per project, each containing a compilation and 256 matching cache lookups. See [startup samples](runtime-startup.csv).

For the twelve-case Mac runner, `/usr/bin/time -l` reported peak resident sizes of 7,979,008 and 8,044,544 bytes for the branch baseline and 7,798,784 bytes in both candidate runs, in ABBA order. This measures the entire runner process. It does not measure memory retained by a large workbook in the desktop app.

## Implementation limits

The compiler selects native routines built with the application and lowers eligible integer expressions into a typed SSA representation. It does not generate machine code at runtime. Unsupported operations, type changes, errors and debugging retain the interpreter. The program cache lives in the open workbook session and compares the complete module text, name and class flag. Designer modules bypass the cache. Closing the workbook discards the entry.

Use the [release gate](README.md#release-regression-gate) with either baseline to reproduce the paired comparison. Each Excel batch runs [excel.ps1](excel.ps1) from the directory containing the extended cases. The benchmark process uses the same generated modules and checks expected answers before accepting timings.
