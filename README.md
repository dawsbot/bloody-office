<img src="assets/Sheets.svg" width="112" alt="Bloody Office Sheets logo">

# Bloody Office Sheets

### 🩸 100,000 rows. 9.8 milliseconds. One CSV.

Open a spreadsheet. Run the numbers. Get on with your day.

Sheets is a native spreadsheet for **macOS, Windows and Linux**. [Blood](https://blood-lang.org/) draws the grid, handles your keystrokes and runs the formulas. Zero embedded browsers.

**[📥 Download Sheets](https://github.com/dawsbot/bloody-office/releases)** · [⚡ Benchmarks](#-sheets-vs-apple-numbers) · [🛠 Build it](#-build-it) · [🌐 Web edition](https://github.com/dawsbot/bloody-office/tree/webview-prototype)

## ⚡ Sheets vs Apple Numbers

Same Mac. Same files. Median of five runs on an **Apple M5 Max** with macOS 27.3.1, Sheets 0.2.3 and Numbers 16.0.

**📂 Open a file**

| Task | Sheets | Apple Numbers |
|---|---:|---:|
| Read 100,000 CSV rows | **9.8 ms** | 762.7 ms |
| Open XLSX with 20,001 formulas | **16.4 ms** | 1,242.1 ms |

**✏️ Edit and save the 10,000-row workbook**

| Task | Sheets | Apple Numbers |
|---|---:|---:|
| Change A1 twenty times | **89.3 ms** | 404.5 ms |
| Write XLSX | **11.5 ms** | 1,752.8 ms |
| Export CSV | **2.8 ms** | 607.7 ms |
| Reopen each app’s own XLSX | **15.6 ms** | 1,808.9 ms |

Both apps exported **all 10,000 rows with matching values**. Both reopened their workbooks with the correct total.

These timings cover file operations and edits. Sheets times its own code. Numbers includes AppleScript overhead, especially for edits. Screen redraw and launch time are outside the test. [Raw runs, methodology and Windows caveats →](docs/BENCHMARKS.md)

## 🧮 Give it a workout

Open a CSV, TSV or simple XLSX. Or click **Example** for a budget you can edit right away.

| Try this | Formula |
|---|---|
| Total open orders in the East | `=SUMIFS(C1:C5,A1:A5,"East",B1:B5,"Open")` |
| Count distinct regions | `=ROWS(UNIQUE(A1:A5))` |
| Add the three largest orders | `=SUM(LARGE(C1:C5,{1,2,3}))` |

**[768/768 formula checks matched Microsoft Excel for Windows](tests/README.md)**, including [50 original cases](tests/excel.tsv) and [718 independently generated cases](tests/independent.tsv).

- **Edit** with F2. Hold Shift and tap the arrows to extend a selection.
- **File** lives in the macOS menu bar. On Windows and Linux, click the **File** tab or press Alt+F. Press Escape to return to the grid.
- **Print** with ⌘P or Ctrl+P. Choose **Print Selection** for just the highlighted cells. The final preview opens in your browser.
- **Save** as XLSX to keep formulas and sheets. CSV exports the active sheet’s values.

### ⚠️ Keep your originals

An unchanged XLSX saves byte for byte. Before overwriting an XLSX, Sheets keeps a numbered copy beside it, such as `Budget.xlsx.backup-1.xlsx`. Editing cells, changing bold or fill, and adding tabs now update the original XLSX archive. Sheets keeps unrelated parts, including embedded charts. Some XML layouts are unsupported. If Sheets cannot safely apply an edit, the save can fail. Keep your originals.

Sheets does not run macros or follow links to other workbooks.

### Work with your data

| Tab | Try it |
|---|---|
| Format | Select cells and choose Number, Currency, Percent or Date. Apply a custom mask like `000000`, `#,##0.00`, `0.0%` or `dd/mm/yyyy`. Formulas still use the numeric value. |
| Data | Select whole records without the header. Sort uses the active cell’s column. Filter by value keeps row 1 and matching rows visible for the current session. Show all clears it. |
| Data | Select a source and destination together. Fill down or right copies formulas with adjusted references or extends a series from two numbers. |
| Layout | Resize the active column or row, or delete it. XLSX saves the dimensions. |
| Insert | Add a row above or a column to the left. Structural edits adjust ordinary references on that sheet. References from other sheets, named ranges, tables and anchored objects can need manual updates. |

For a **PivotTable or bar chart**, select two columns with distinct headers, category labels on the left and numeric values on the right. Choose **Insert → PivotTable** to sum by category or **Insert → Bar chart** for a linked view. Each creates a new tab and a native XLSX object. Choose **Insert → Refresh** on a pivot tab after changing the source. The source range is fixed and supports up to 10,000 data rows. The chart preview shows the first 12 rows. Multi-field pivots, slicers and general chart editing are still pending.

## Excel compatibility roadmap

In implementation order. Each box covers the full item.

- [x] Preserve workbook features on save, including formatting, relationships and embedded content, for supported XLSX edits.
- [ ] Support advanced references and formula-aware copy/paste, including mixed, cross-sheet, named and structured references.
- [ ] Expand formula coverage, spill dynamic arrays and recalculate only affected formulas.
- [ ] Expand formatting, sorting, filtering and Excel tables.
- [ ] Expand PivotTables and charts beyond two-column sums and bar charts.
- [ ] Support VBA and Power Query.

### Working so far

- Formula support includes `COUNTIF`, `COUNTA`, `SUMSQ`, `TEXT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `CONCAT`, `CONCATENATE`, `LOWER`, `UPPER`, `DATE`, `TODAY`, `IFNA`, `IFS` and `SWITCH`. Dates use the 1900 date system.
- `VLOOKUP`, `HLOOKUP`, `MATCH`, `XLOOKUP` and `XMATCH` support exact, approximate and wildcard searches. Use sorted inputs for classic approximate lookups. `INDIRECT` supports A1 references and `OFFSET` supports positive range sizes.
- XLSX import follows worksheet relationships, including reordered sheets. New tabs get their own worksheet files and relationships.
- Bold and fill edits keep the cell’s number format, border and alignment. Other cells sharing its original style stay unchanged. Merged ranges, validation rules and drawings survive these edits.
- Sheets refreshes cached results for supported scalar formulas on edited sheets. Other formulas may need recalculation in Excel.
- Reference another tab with `=SUM('Q1 Sales'!B2:B10)`. Changes to source cells update linked tabs and their saved formula results.
- Use imported workbook and worksheet names for static ranges, such as `=SUM(OrdersTotal)`. Imported Excel tables support column and current-row references like `=SUM(Orders[Amount])` and `=[@Units]*[@Price]`. Creating names and tables, dynamic named formulas and 3D sheet ranges remain unsupported.
- Copying formulas within Sheets adjusts relative references and honors `$A1`, `A$1` and `$A$1`. Whole rows and columns work within calculation limits.
- Arrays spill into empty cells. Try `=SEQUENCE(3,2)` in A1 and `=SUM(A1#)` in D1. A blocked spill returns `#SPILL!`.
- Single-cell edits recalculate dependent formulas on independent sheets. Workbooks with cross-sheet links, imported ranges or tables recalculate across tabs. Bulk edits, spilling sheets and large dependency chains can also trigger a full recalculation.

## 🛠 Build it

On Apple Silicon, install Blood 0.0.26, Xcode Command Line Tools, `fd` and `ripgrep`.

```sh
./scripts/build.sh macos
open dist/Sheets.app
```

Run `./scripts/build.sh` for all three targets. Windows uses `uv` to install Zig 0.15.2. Linux needs Docker with amd64 support. Both x64 builds require x86-64-v3.

On Ubuntu 24.04, keep `libwgpu_native.so` beside `Sheets`. You’ll need Vulkan and the desktop libraries. Enter full file paths in the File tab.
