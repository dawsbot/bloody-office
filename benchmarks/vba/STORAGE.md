# VBA storage and string performance

Baseline commit `a6282710` and the working tree on `bench/vba-engines`. Both builds ran the [same eight macros](prepare.py). Values are median milliseconds per macro. Speedup is baseline divided by current time. The [earlier comparison](README.md) used a different measurement session.

| Workload | Mac before | Mac after | Speedup | Windows before | Windows after | Speedup |
|---|---:|---:|---:|---:|---:|---:|
| Long loop | 17.739 | 15.404 | 1.15× | 44.004 | 34.631 | 1.27× |
| Calls | 6.320 | 5.478 | 1.15× | 18.055 | 17.282 | 1.04× |
| Arrays | 1.836 | 1.329 | 1.38× | 4.727 | 3.113 | 1.52× |
| Strings | 4.832 | 2.871 | 1.68× | 14.353 | 8.323 | 1.72× |
| Recursion | 2.971 | 2.960 | 1.00× | 8.168 | 8.644 | 0.94× |
| Classes | 3.393 | 3.341 | 1.02× | 9.428 | 10.108 | 0.93× |
| Dictionary | 1.902 | 0.463 | 4.11× | 4.587 | 1.374 | 3.34× |
| Worksheet | 0.731 | 0.696 | 1.05× | 2.018 | 2.189 | 0.92× |

Windows recursion, class calls and worksheet access took 5.8%, 7.2% and 8.5% longer. Both current batches were slower on those workloads. The CPU samples below cover macOS only, so the cause on Windows is still open. Small differences are sensitive to run-to-run variation.

## What changed

- Dictionary lookup uses a hash index over normalized keys. The original key values retain their types, spelling and insertion order. Removing a key still requires updating the following indices.
- Long and Double arrays use contiguous 4-byte and 8-byte elements. Declared numeric scalars hold primitive payloads inline and still carry slot metadata. Variants retain dynamic storage. Generic operations can materialize VBA values.
- Substrings scan the requested prefix and copy the resulting slice once. Common string operations and single-argument numeric functions bypass temporary argument vectors where possible.

## Profiles

In the [macOS CPU samples](storage-cpu.csv), dictionary dispatch fell from 281 to 24 top-of-stack samples and platform memcmp went from 242 to below the reporting threshold. Numeric slot checks in the loop dropped from 223 to 50. Session dispatch remained the largest sampled cost in loops and arrays. These are counts from separate one-second samples of repeated runs. They describe where time was spent. Use the [timings](storage-timings.csv) for per-run comparisons.

The separate macOS process memory measurement used `blood bench -k vba --samples 9 --warmup-ms 100 --min-ms 10`. Array peak RSS fell from 6.1 to 3.7 MiB. Calls and the loop stayed at 3.5 and 3.3 MiB respectively.

## Reproduction

1. Use the same harness in both source trees. Run `sh benchmarks/vba/profile.sh before` on the baseline and `sh benchmarks/vba/profile.sh after` on the modified tree. Keep both output directories under the same build directory. The macOS release builds include symbols for `sample` at 1 ms intervals.
2. Run `sh benchmarks/vba/build-sheets.sh` for each version with the Windows toolchain configured. Keep each build/Bench.exe separately.
3. On each machine run the release binaries from the directory containing cases/ in baseline, current, current, baseline order. Save stderr in build/mac-1.txt through build/mac-4.txt and build/windows-1.txt through build/windows-4.txt. Run `python3 benchmarks/vba/compare-storage.py` to validate counts and summarize.
4. The Mac used an Apple M5 Max and Windows used an Intel Core i7-8559U. Each process discarded two warmups per workload and timed nine calls with fresh runtimes. Each median covers 18 checked calls. Compilation, runtime setup, worksheet creation and result checks were outside the timer. Worksheet access uses the in-memory Sheets model.
