# VBA runtime performance

Tested on Apple M5 Max macOS and Intel Core i7-8559U Windows x64. Both comparisons use the [paired regression gate](README.md#release-regression-gate). The gate measures how long checked macros take to run. Negative percentages mean less time. Each row covers 36 timed runs per version on each machine.

The candidate is the modified benchmark worktree at `a628271`. The first comparison uses release `v0.2.118` (`f0f679c`). The second isolates this pass against the [previous storage implementation](STORAGE.md) on the same worktree, saved before these edits. The release contains other changes since the worktree branched.

## Against v0.2.118

[Raw timings](performance-base.csv) use nanoseconds. The table shows milliseconds and paired changes.

| Workload | Mac before | Mac after | Change | Windows before | Windows after | Change |
|---|---:|---:|---:|---:|---:|---:|
| hot_loop | 17.459 | 10.660 | -38.3% | 44.582 | 25.168 | -43.7% |
| calls | 6.246 | 4.646 | -25.6% | 16.695 | 13.780 | -17.5% |
| arrays | 1.773 | 1.053 | -40.3% | 4.833 | 2.298 | -52.6% |
| strings | 4.786 | 2.597 | -45.9% | 14.176 | 7.838 | -44.5% |
| recursion | 2.928 | 2.443 | -16.4% | 8.086 | 6.369 | -21.2% |
| classes | 3.349 | 2.836 | -15.1% | 9.407 | 7.219 | -23.8% |
| dictionary | 1.815 | 0.308 | -83.0% | 4.406 | 0.963 | -78.1% |
| worksheet | 0.713 | 0.280 | -60.9% | 2.066 | 0.765 | -63.0% |

## Against the storage pass

[Raw timings](performance-prior.csv) use nanoseconds. The table shows milliseconds and paired changes.

| Workload | Mac before | Mac after | Change | Windows before | Windows after | Change |
|---|---:|---:|---:|---:|---:|---:|
| hot_loop | 14.562 | 11.184 | -24.9% | 35.995 | 25.492 | -29.4% |
| calls | 5.347 | 4.653 | -13.3% | 17.657 | 13.920 | -21.5% |
| arrays | 1.281 | 0.999 | -22.1% | 3.209 | 2.354 | -26.3% |
| strings | 2.837 | 2.593 | -8.6% | 8.413 | 7.957 | -6.4% |
| recursion | 2.945 | 2.465 | -16.4% | 9.221 | 6.465 | -30.2% |
| classes | 3.354 | 2.827 | -15.8% | 11.011 | 7.408 | -32.2% |
| dictionary | 0.460 | 0.307 | -33.3% | 1.415 | 0.978 | -30.9% |
| worksheet | 0.683 | 0.279 | -59.2% | 2.162 | 0.781 | -64.2% |

## Heap allocations per macro

Separate macOS release runs used `std.perf.heap_allocs()` around one checked invocation after two warmups. The baseline is the previous storage pass. These counts include frame setup and runtime helpers. They measure allocation events, not peak memory or allocated bytes.

| Workload | Storage pass | Current |
|---|---:|---:|
| hot_loop | 15 | 16 |
| calls | 50,015 | 16 |
| arrays | 21 | 21 |
| strings | 10,016 | 10,016 |
| recursion | 66,901 | 8,484 |
| classes | 80,023 | 10,029 |
| dictionary | 8,071 | 2,071 |
| worksheet | 8,073 | 1,041 |

The intermediate build still allocated 50,016 times on the 50,000-call workload. Borrowing the procedure list removed one allocation per call. The other changes were measured together, so the counts cannot isolate the cost of Variant boxing alone. The frame pool adds one initial allocation in the loop workload.

## Scope

- Dynamic values now live inline, trading larger scalar slots for fewer allocations. Numeric arrays remain packed.
- Procedure metadata resolves after all modules load. Up to 32 cleared frame containers are reused per runtime. Arguments still support named, optional, ByRef and variadic forms.
- Class procedure lookup uses a compiled table per class with getter precedence. Fields and dynamic objects retain runtime checks. Eligible Cells(row, column).Value and Value2 expressions access the active sheet directly. Shadowed, resumable and complex calls use ordinary dispatch.
- Numeric loop bodies and Next run in one dispatch loop. Statement budgets, source positions and errors remain per statement. Breakpoints and stepping use normal dispatch.
