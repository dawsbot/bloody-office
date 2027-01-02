# Large-workbook performance

`blood bench -k large` runs these benchmarks. [src/perf_bench.blood](../src/perf_bench.blood) builds every fixture in memory, so the repository contains no large files. Each `perf_*` entry in the same file runs one workload for `blood profile`, for example `blood profile sheets.perf_full_recalc --release --lines`.

## Formula plans, criteria indexes and running totals

Apple M5 Max, macOS 27.3. `blood bench -k large` (-O3), 5 samples after and 3 to 7 before. "Before" is main at 0.2.98 ([47d79a1](https://github.com/dawsbot/bloody-office/commit/47d79a1)) with the same benchmark file. The runs alternated as after, before, after, and the formula rows were run in two more before/after pairs. Each median is typical of its runs. Other agents were using the machine, so single runs varied by up to 30%. The criteria fixtures have 10,000 rows, with a number from 0 to 96 in B and `Cat 0` to `Cat 88` in D.

| Benchmark | Workload | Before | After | Peak RSS before → after |
|---|---|---:|---:|---:|
| `countif` | `=COUNTIF(B:B,Bn)` | 3.40 s | 11.6 ms | 16 → 15 MiB |
| `countif_text` | `=COUNTIF(D:D,Dn)` | 4.51 s | 12.1 ms | 16 → 15 MiB |
| `sumif` | `=SUMIF(B:B,Bn,A:A)` | 5.62 s | 15.5 ms | 16 → 16 MiB |
| `countifs` | `=COUNTIFS(B:B,Bn,D:D,Dn)` | 5.98 s | 32.9 ms | 21 → 17 MiB |
| `sumifs` | `=SUMIFS(A:A,B:B,Bn,A:A,">"&An)` | 8.40 s | 27.8 ms | 27 → 21 MiB |
| `averageif` | `=AVERAGEIF(B:B,Bn,A:A)` | 5.90 s | 16.8 ms | 21 → 17 MiB |
| `averageifs` | `=AVERAGEIFS(A:A,D:D,Dn)` | 6.87 s | 17.6 ms | 21 → 17 MiB |
| `running_total` | `=SUM($A$1:An)` | 1.37 s | 3.4 ms | 28 → 13 MiB |
| `full_recalc` | Recalculate the 50,000-formula chain | 28.2 ms | 15.4 ms | 32 → 43 MiB |
| `edit_chain` | Edit A1, which dirties all 50,000 formulas | 16.9 ms | 10.1 ms | 46 → 56 MiB |
| `edit_recalc` | Edit one value near the end of the chain | 0.56 ms | 0.34 ms | 41 → 50 MiB |
| `type_entry` | Type "123" and Enter in the 4,000,000-cell sheet | 1.63 ms | 0.95 ms | 617 → 622 MiB |
| `share_column` | 10,000 rows of `=An/SUM(A:A)` | 5.9 ms | 4.1 ms | 13 → 16 MiB |
| `lookup_column` | 10,000 rows of `=VLOOKUP(n,A:B,2,FALSE)` | 11.6 ms | 10.4 ms | 15 → 16 MiB |
| `fill_down` | Fill `=A1*2+1` down 100,000 rows | 81.8 ms | 72.6 ms | 113 → 160 MiB |
| `open_formulas` | Open the 50,000-formula chain | 44.9 ms | 42.5 ms | 43 → 59 MiB |
| `save_formulas` | Save the 50,000-formula chain | 27.2 ms | 27.5 ms | 39 → 52 MiB |

`open_values`, `save`, `sort`, `sort_text` and `draw` read no formulas. Their times did not change beyond the noise of the runs. A first run of the criteria and running-total fixtures on 0.2.96 gave times within 20% of these.

Memory rises by 200 to 500 bytes for each formula that has a plan. The RSS of `save_formulas` includes the plans built when its fixture is calculated.

### What changed

- **Formula plans** ([src/formula_plans.blood](../src/formula_plans.blood)). The evaluator still works on formula text, so a plan covers only arithmetic, comparison and concatenation of literals and cell references, such as `=C5+B6` or `=-(A1*3)%`. Everything else stays as text inside the plan and is evaluated as before. The plan is split once for each cell, and its nodes make the same decisions, budget charges and calls as the text evaluator. Each use compares the stored formula text with the cell's text, so edits, fills, inserted or deleted rows and columns need no separate invalidation. References that name a sheet stay text, so renaming a sheet has no effect on plans. While a workbook has defined names or tables, cell references are read as text, because a name can shadow them.
- **Smaller grids** ([src/grid_marks.blood](../src/grid_marks.blood)). A `Grid` is returned by value at every evaluation step. It had five maps of per-item marks (captured functions, references, icons, number formats and entity fields), 640 of its 736 bytes. Each is now a `Marks` value that holds a map only while it has entries. A `Grid` is 216 bytes. In a profile of a full recalculation with plans, memory moves fell from 30% of the time to under 5%.
- **Criteria indexes** ([src/criteria_index.blood](../src/criteria_index.blood)). During a pass, COUNTIF, SUMIF, AVERAGEIF, COUNTIFS, SUMIFS, AVERAGEIFS, MAXIFS and MINIFS share the cells gathered for the same ranges, along with their dependencies, once a second formula reads them. An `=` criterion without wildcards looks up its rows in an index of the range, where equal numbers, logical values and text (ignoring case) share a key. The rows from the most selective criterion are tested against the other criteria in ascending order. Sums therefore add the same numbers in the same order, and the first error found is the same. Ranges that contain a cell still being evaluated are gathered again, so cycles are still reported.
- **Running totals** ([src/running_totals.blood](../src/running_totals.blood)). `SUM` of one column from a fixed top row keeps prefix sums for the pass, extended only as far as a formula reads. Each prefix adds the same numbers in the same order as `SUM`, and the first error in the column ends the valid prefixes. A spill while reading, a picture or entity in the column, or a cell still being evaluated sends the formula to the plain evaluation.
- **Workbook checks.** `needs_workbook` skips formulas without a function call instead of uppercasing them and searching for a dozen names.

Shared results charge fewer budget steps than the formulas calculated alone. A formula that showed `#LIMIT!` can therefore calculate now. All other results are the same. Tests compare shared criteria, running totals and plans with the same formulas calculated alone, or before and after edits and defined names.

## Earlier results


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

### What changed

- **Open.** The settings readers scanned the whole worksheet part nine times and converted it to text seven times, cell data included. They now read one frame with the `<sheetData>` body removed. Cell attributes are read in one pass.
- **Save.** Cell labels go straight into the output buffer. Checking a cell for `TRUE` or `FALSE` no longer allocates.
- **Part limits.** Worksheet parts may inflate to 512 MiB, and a workbook to 1 GiB in total. The 256 MiB limit on the compressed archive is unchanged.
- **Undo entries.** Style and layout changes are boxed. An undo entry is now 96 bytes instead of 1,928, so filling or sorting 100,000 cells no longer builds a stack of several hundred megabytes.
- **Sorting.** Text keys are displayed and uppercased once per row instead of twice per comparison. Sheets without styles skip sixteen style lookups per cell during sort and fill.
- **Evaluation.** Branch results are moved instead of cloning each operand grid.
- **Per-formula budget.** Each formula gets its own 5,000,000-step budget, so long columns of totals and lookups calculate all the way down.
- **Pass memo** ([src/calc_memo.blood](../src/calc_memo.blood)). During a calculation pass, the result of an aggregate over one plain range is reused, along with its dependencies. Examples are `SUM(A:A)` and `MAX($B$2:$B$9000)`. The populated cells of a wide range are listed once, and exact-match lookup keys are indexed once. Memoization starts when a second formula reads the same range, and any new spill clears the memo. Tests compare shared aggregates and lookups with the same formulas calculated alone.

## Remaining bottlenecks

- **Most formulas still run from text.** Plans cover only arithmetic over literals and cell references. Function calls, ranges, names, tables and references to other sheets are parsed again on every evaluation. Once a workbook has defined names or tables, cell references in plans are read as text too.
- **Constant cells are parsed on every read.** `cell` converts the text of a number cell with `parse_f64` each time a formula reads it. Reading a 10,000-row range parses 10,000 numbers.
- **Criteria other than `=` still test every row.** Inequalities such as `">"&An`, wildcards, and `<>` share the gathered cells but compare every row, so a column of them is still quadratic, with a small constant.
- **Running totals need a fixed top row.** Sliding windows such as `SUM(An:An+9)` and running totals over several columns use the plain evaluation.
- **Plans cost 200 to 500 bytes per formula.** Each node is a separate allocation, and each plan keeps a copy of its formula text.
- **Deflate is about half of saving a large sheet.** The `zip` package has no faster compression level. Cells are written as inline strings rather than shared strings, so the XML is about 50 bytes per cell.
- **Parsing the worksheet XML takes about 560 ms for 4,000,000 cells.** The main costs are tokenizing and building strings for each cell.

## VBA execution

Run `blood bench -k vba --samples 9 --warmup-ms 100 --min-ms 10`. Each benchmark compiles the VBA once, starts a fresh runtime for each invocation and checks the returned Double. Reusing a runtime across samples would accumulate steps against the macro's statement limit.

Median elapsed time on an Apple M5 Max with Blood 0.0.26 at `-O3`, using the same [benchmark source](../src/vba_bench.blood) on both builds. Other work ran on the machine during measurement.

| VBA workload | Before (60ef0d6) | With typed bytecode | Speedup |
|---|---:|---:|---:|
| Sum 1,000,000 Long counters into a Double | 112.83 ms | 17.47 ms | 6.5× |
| Call a one-statement ByVal function 50,000 times | 21.20 ms | 5.81 ms | 3.6× |
| Write and read 50,000 Long array elements | 19.81 ms | 1.74 ms | 11.4× |

The compiler assigns local slot numbers and emits one [instruction](../src/vba_bytecode.blood) per statement. It specializes numeric copies, addition, subtraction, multiplication, one-dimensional array access and Long loop counters. Other statements and failed type or bounds checks use the full evaluator. Stepping and breakpoints use the original session path. These measurements exclude file loading, compilation, worksheet operations and debugging.
