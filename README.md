# Bloody Office Sheets

A desktop spreadsheet written in Blood. The native build uses Blood UI for the grid, toolbar, text fields and keyboard handling. No browser engine runs in the desktop app.

[Private releases](https://github.com/dawsbot/bloody-office/releases) include an optional offline web edition. Its JavaScript UI and WebAssembly engine are preserved on the [webview-prototype branch](https://github.com/dawsbot/bloody-office/tree/webview-prototype). The two editions have different feature sets.

## Build on Apple Silicon

Install Blood 0.0.26, Xcode command line tools, fd and ripgrep. The Windows cross-build uses uv to install Zig 0.15.2 locally. Linux requires Docker with amd64 support and downloads the pinned wgpu-native library.

Run `./build.sh` for all targets or specify `macos`, `windows` or `linux`. The script checks, lints and tests the package. Build outputs are in `dist/`. Run `open dist/Sheets.app` on macOS. On Linux keep libwgpu_native.so beside Sheets. The Linux build targets Ubuntu 24.04 with Vulkan and desktop libraries. The x64 targets require x86-64-v3.

## Use

Click Example to add a budget. Select a cell and use the formula bar or F2. Shift + arrows extends a range. Use Command on Mac or Ctrl elsewhere with A, C, X, V, B, Z, Y, O or S. Shortcuts in the formula editor may act on text. Page Up and Page Down move 20 rows.

Choose **File** in the upper left of the Sheets window, then **Print preview** or **Print selection**. Command-P or Ctrl-P previews the active sheet. The default browser opens a local page with a **Print or save PDF** button. A temporary HTML copy is kept in the user cache until normal app exit. The preview limit is 200,000 cells and 64 columns.

Open CSV, TSV or simple XLSX workbooks. On Linux enter the full file path in the toolbar. Save XLSX to keep sheets and formulas. CSV exports active-sheet values. Save before closing. Keep originals since complex workbook features, formatting and sheet relationships may be lost. No macros or cross-sheet references.

Formulas support arithmetic, percentages, comparisons, text concatenation, and array constants. Editing recalculates all formulas.

- Use SUM, COUNT, AVERAGE, MIN, MAX, MEDIAN, LARGE and ROUND for calculations.
- Use SUMPRODUCT with array masks, or SUMIF, SUMIFS, COUNTIFS, AVERAGEIFS and MAXIFS with comparisons, cell references and wildcards.
- Combine IF, IFERROR, AND, OR and LET with INDEX and exact lookups. Specify 0 for MATCH and FALSE for VLOOKUP. XLOOKUP accepts an optional fallback.
- Use SEQUENCE, FILTER, UNIQUE and SORT inside formulas that return one value, such as `=ROWS(UNIQUE(A1:A5))`. Filtering, deduplication and sorting operate on rows. Multi-cell results show `#SPILL!` because the grid does not yet populate adjacent cells.

See the [Excel compatibility tests](tests/README.md) for the formulas and reference values.

## Profiling

Only run `Sheets.exe --profile` inside an isolated scratch directory. It reads numbers.csv and model.xlsx, overwrites blood.xlsx, blood.csv, ready.txt and stage files, then quits. See [BENCHMARKS.md](BENCHMARKS.md).
