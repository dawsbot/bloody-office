# Large-workbook performance

`blood bench -k large` runs these benchmarks. [src/perf_bench.blood](../src/perf_bench.blood) builds every fixture in memory, so the repository contains no large files. Each `perf_*` entry in the same file runs one workload for `blood profile`, for example `blood profile sheets.perf_full_recalc --release --lines`.

## Results

Apple M5 Max, macOS 27.3. `blood bench -k large --samples 5` (-O3). "Before" is 0.2.94 ([25d6660](https://github.com/dawsbot/bloody-office/commit/25d6660)) with the same benchmark file. The runs alternated as before, after, before, after. This table shows the second pair. The first pair agreed within 7%, except that the lookup column took 45 ms in its first "before" run. Other agents were using the machine during the runs.

| Benchmark | Workload | Before | After | Peak RSS before → after |
|---|---|---:|---:|---:|
| `open_values` | Open an XLSX with 200,000 rows × 20 columns of mixed values | fails¹ | 690 ms | 0.89 → 1.51 GiB² |
| `open_formulas` | Open an XLSX with a 50,000-formula dependency chain | 75.5 ms | 44.9 ms | 52 → 43 MiB |
| `full_recalc` | Recalculate the 50,000-formula chain | 35.1 ms | 28.1 ms | 36 → 32 MiB |
| `edit_recalc` | Edit one value near the end of the chain | 0.53 ms | 0.56 ms | 41 → 41 MiB |
| `edit_chain` | Edit A1, which dirties all 50,000 formulas | 19.0 ms | 16.6 ms | 55 → 46 MiB |
| `type_entry` | Type "123" and Enter in a 4,000,000-cell sheet that also contains the chain | 1.64 ms | 1.61 ms | 617 → 617 MiB |
| `share_column` | 10,000 rows of `=An/SUM(A:A)` | 58.4 ms, wrong³ | 5.8 ms | 11 → 13 MiB |
| `lookup_column` | 10,000 rows of `=VLOOKUP(n,A:B,2,FALSE)` | 67.3 ms, wrong³ | 11.3 ms | 11 → 15 MiB |
| `fill_down` | Fill `=A1*2+1` down 100,000 rows⁴ | 110.0 ms | 80.4 ms | 511 → 113 MiB |
| `sort` | Sort 100,000 rows × 2 columns by number⁴ | 48.3 ms | 26.5 ms | 918 → 121 MiB |
| `sort_text` | Sort the same rows by text⁴ | 47.5 ms | 20.9 ms | 477 → 76 MiB |
| `draw` | Lay out the viewport at row 199,940 of the 4,000,000-cell sheet | 0.32 ms | 0.31 ms | 356 → 356 MiB |
| `save` | Save the 200,000 × 20 sheet as XLSX | 913 ms | 732 ms | 887 → 887 MiB |
| `save_formulas` | Save the 50,000-formula chain | 29.3 ms | 27.1 ms | 39 → 39 MiB |

1. A 200,000 × 20 sheet has about 200 MiB of worksheet XML. Sheets saved the workbook but could not reopen it because parts were limited to 96 MiB. The "before" time is the immediate rejection.
2. The peak includes the fixture and its packed bytes, which are still in memory.
3. Each formula spends about one step per row. All formulas in a calculation shared one 5,000,000-step budget, so rows after the first 2,200 showed `#LIMIT!`.
4. The time includes cloning the fixture book for each iteration. The undo stack accounts for the memory saved.

Peak RSS is for the entire benchmark process. Before the changes, it included the undo stacks that fill and sort left from earlier iterations.

## What changed

- **Open.** The settings readers scanned the whole worksheet part nine times and converted it to text seven times, cell data included. They now read one frame with the `<sheetData>` body removed. Cell attributes are read in one pass.
- **Save.** Cell labels go straight into the output buffer. Checking a cell for `TRUE` or `FALSE` no longer allocates.
- **Part limits.** Worksheet parts may inflate to 512 MiB, and a workbook to 1 GiB in total. The 256 MiB limit on the compressed archive is unchanged.
- **Undo entries.** Style and layout changes are boxed. An undo entry is now 96 bytes instead of 1,928, so filling or sorting 100,000 cells no longer builds a stack of several hundred megabytes.
- **Sorting.** Text keys are displayed and uppercased once per row instead of twice per comparison. Sheets without styles skip sixteen style lookups per cell during sort and fill.
- **Evaluation.** Branch results are moved instead of cloning each operand grid.
- **Per-formula budget.** Each formula gets its own 5,000,000-step budget, so long columns of totals and lookups calculate all the way down.
- **Pass memo** ([src/calc_memo.blood](../src/calc_memo.blood)). During a calculation pass, the result of an aggregate over one plain range is reused, along with its dependencies. Examples are `SUM(A:A)` and `MAX($B$2:$B$9000)`. The populated cells of a wide range are listed once, and exact-match lookup keys are indexed once. Memoization starts when a second formula reads the same range, and any new spill clears the memo. Tests compare shared aggregates and lookups with the same formulas calculated alone.

## Remaining bottlenecks

- **The evaluator reparses the formula text on every evaluation.** A `Grid` is 736 bytes and gets copied on every return. Memory moves account for about 20% of a full recalculation. Caching parsed formulas, or making grids smaller, would speed up every workload that involves formulas.
- **A criterion that changes on every row is still quadratic.** For example, 10,000 rows of `COUNTIF(B:B,Bn)` take 3.2 s and `SUMIF(B:B,Bn,A:A)` takes 5.7 s. Running totals such as `SUM($A$1:An)` take 1.5 s. These now calculate correctly; before, they showed `#LIMIT!`.
- **Deflate is about half of saving a large sheet.** The `zip` package has no faster compression level. Cells are written as inline strings rather than shared strings, so the XML is about 50 bytes per cell.
- **Parsing the worksheet XML takes about 560 ms for 4,000,000 cells.** The main costs are tokenizing and building strings for each cell.
