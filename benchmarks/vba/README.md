# VBA benchmark on Windows

See the [latest twelve-workload comparison](RUNTIME.md) for the current runtime, regression results and compilation costs.

## Earlier eight-workload comparison

The optimized build and Excel 16.0 build 20729 ran on the same Windows lab machine in Sheets, Excel, Excel, Sheets order. Each batch discarded two warmups and retained nine checked calls per workload. [Raw timings](excel-comparison.csv) are in milliseconds. See [release comparisons](PERFORMANCE.md) for the separate regression gate.

Excel won six of seven language tests. Sheets took 2.21 times as long using the geometric mean of the seven ratios of median times. Each workload has equal weight. The worksheet row measures different hosts and is excluded from this aggregate.

| Workload | Sheets ms | Excel ms |
|---|---:|---:|
| Loop | 25.049 | 15.040 |
| Calls | 13.731 | 3.457 |
| Arrays | 2.294 | 1.816 |
| Strings | 7.952 | 2.407 |
| Recursion | 6.371 | 0.866 |
| Classes | 7.359 | 1.451 |
| Dictionary | 0.967 | 3.908 |
| Worksheet | 0.776 | 47.362 |

## Original five-engine baseline

All five engines ran sequentially on the same Intel Core i7-8559U Windows x64 lab machine, build 26300. Each time is the median of nine checked runs in milliseconds. Lower is faster. [Timings](timings.csv) contains individual measurements where exposed by the runner. [Workloads](prepare.py) generates the first three from [the existing benchmarks](../../src/vba_bench.blood).

Sheets finished fourth on six language workloads, second on the dictionary and first among the three worksheet hosts. RD-VBA won the loop and array tests, vba-ng won calls, recursion and classes, and Excel won strings and dictionaries.

| Workload | Sheets | Excel | RD-VBA | vba-ng | Calc |
|---|---:|---:|---:|---:|---:|
| hot_loop | 62.600 | 15.378 | 2.345 | 10.901 | 1946.045 |
| calls | 22.549 | 3.336 | 4.508 | 1.377 | 586.969 |
| arrays | 6.022 | 1.505 | 0.538 | 3.118 | 279.267 |
| strings | 19.834 | 2.283 | 6.466 | 5.346 | 81.041 |
| recursion | 10.464 | 0.781 | 0.689 | 0.330 | 75.539 |
| classes | 11.936 | 1.138 | 1.150 | 0.735 | 65.285 |
| dictionary | 5.782 | 3.705 | 16.348 | 185.312 | 556.208 |
| worksheet | 2.512 | 52.174 | N/A | N/A | 258.540 |

The language tests use a million-iteration Long loop with a Double sum, 50,000 calls to Twice, 50,000 array writes and reads, 10,000 string extractions with case conversion and character codes, recursive Fibonacci of 18, 10,000 method calls on a Counter object, and 1,000 dictionary inserts followed by 1,000 lookups.

**Worksheet access is a separate host test.** The macro writes and reads 1,000 individual cells. Sheets uses its in-memory worksheet model with a fresh page, while Excel and Calc use live workbooks with the same cells overwritten after warmup. The timer excludes drawing the Sheets UI, saving the workbook and checking any downstream calculation. The standalone RD-VBA and vba-ng runners both rejected the Excel global Cells. This leaves two cells unmeasured.

## Measurement details

Each engine loads the source before timing. The harness checks the returned number on every iteration. The sample includes one invocation through the relevant host interface, so overhead matters especially for sub-millisecond results. CPU frequency, background activity and .NET tiering can change the results. The timing excludes process startup and initial compilation. The samples cover only these inputs and execution modes.

- **Sheets** at a628271, Blood 0.0.26, Windows x64 release IR compiled at -O3. Two warmups, then timed vba_call_macro calls with fresh runtime state.
- **Microsoft Excel** 16.0 build 20729. A dedicated hidden COM instance loads the modules into a new workbook per test. Events and screen updating are off. Stopwatch includes one Application.Run call per sample after two warmups.
- **[RD-VBA](https://github.com/rubberduck-vba/RDCore/releases/tag/v0.7.2-alpha)** 0.7.2-alpha, .NET 11.0.1, compiled engine with the default Debug program configuration. The built-in rdc bench warms until the JIT settles and reports the median. Its timed BenchRun wrapper raises error 513 on a wrong result. Individual sample times are unavailable in its CLI output.
- **[vba-ng](https://github.com/er0080/vba-ng/tree/49f6a0e7acf29e6caa4ee4e7b5fa9e71fcc2bd57)** at 49f6a0e7, .NET 10 SDK 10.0.405. The Release harness uses the project's standard CSharpCompiler settings (Debug optimization for generated IL), a COM provider and 31 warmups. Stopwatch includes one reflection call per sample.
- **LibreOffice Calc** 26.8.4.1 runs headless in a temporary profile with Option VBASupport 1. Two warmups, then one UNO script invocation per sample through the bundled Python. Class modules use Option ClassModule.

## Reproduce

1. From this folder run `python3 prepare.py` on macOS. Run `./build-sheets.sh` with the repository's Windows build prerequisites. Set SHEETS_TOOLS to an absolute path containing ziglang if this worktree has no .tools directory. The script substitutes the benchmark entry point in a build copy and emits build/Bench.exe at the repository root.
2. In a fresh Windows x64 folder copy Bench.exe, cases, harness, excel.ps1, measure.ps1 and calc.py. Use an Excel lab with VBProject access and LibreOffice installed. Keep these files outside the repository on the lab.
3. Extract the pinned RDCore win-x64 release in that folder, .NET 11.0.1 x64 runtime under net11, the .NET 10.0.405 x64 SDK under sdk, and the pinned vba-ng source tree under ng. Build with `./sdk/dotnet.exe build harness -c Release`.
4. Run measure.ps1 from that folder. Copy the samples directory back here and run `python3 summarize.py`. The summary validates sample counts and excludes paths and diagnostics from the CSV. Keep the raw logs private because they contain machine-specific paths.

See the [storage and string profiles](STORAGE.md) for the subsequent paired Sheets measurements.

## Release regression gate

The full `./scripts/build.sh` runs `python3 benchmarks/vba/gate.py all` automatically. Run the gate directly on macOS to check just the VBA runtime. Pass `mac` or `windows` instead of `all` for one platform. Single-target app builds remain available without the lab.

The gate selects the highest local stable `vX.Y.Z` tag. Fetch tags before starting release work and run the gate before tagging the new release. Use `--baseline v0.2.118` to reproduce a particular comparison. The runner builds both sources from scratch with the same harness, flags and compiler. It includes working tree edits in the candidate. Windows requires the Zig toolchain from scripts/build.sh, SSH and SCP access to the PowerShell lab configured through `EXCEL_SSH_HOST` or `sheets.excelHost`. The lab files live in a unique temporary directory removed after each run.

The gate adds [four additional cases](extended.py) to the original eight. These exercise Variant overflow promotion, a descending polynomial sum with a fractional seed, a branching ByRef procedure and irregular array indexing across a negative lower bound. Python computes their expected values independently. Run `python3 prepare.py --extended` to inspect their VBA sources.

The twelve workloads each discard two warmups and check nine timed macro calls per process. Each call starts with a fresh runtime. Compilation, startup, host setup and result checks are outside the timer. The order is ABBA ABBA with baseline A and candidate B. Each adjacent pair gives a ratio of candidate to baseline median time. A median of the four ratios above 1.02 fails that workload and the build. Missing, incorrect or incomplete runs also fail. Times printed in milliseconds are medians of batch medians, so dividing the two printed numbers can differ slightly from the paired percentage. Preserve `build/vba-gate.csv` for all raw nanosecond timings. Run `python3 benchmarks/vba/test_gate.py` to test the decision rule.

Run `sh benchmarks/vba/allocations.sh` for separate heap allocation counts on macOS. Pass a second source tree as the script's single argument to profile an earlier copy with the same harness. See [optimization results](PERFORMANCE.md).
