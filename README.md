# Bloody Office Sheets

Run the matching binary in `dist/` or open `dist/Sheets.html` directly. Each executable contains the complete offline spreadsheet. It writes the page to the user cache and opens it in the default browser. Pass `--extract` to print the path without opening it.

- macOS on Apple Silicon
- Linux x86-64-v3 with glibc 2.28+ and xdg-open
- Windows x86-64-v3

Click **Example** for a sample budget. Type to replace a cell, double-click to edit it, drag to select, and use the formula bar to edit expressions. Click **Save XLSX** to download a workbook. Browser drafts depend on local file storage and may disappear when clearing the cache.

## Scope

Blood handles arithmetic, cell dependencies, error detection, ranges and CSV processing in WebAssembly. The browser UI uses JavaScript, ExcelJS for XLSX and Lucide icons. No server is required.

Supports +, -, *, /, ^, %, parentheses, absolute and relative references, SUM, AVERAGE, MIN, MAX and COUNT within one sheet. CSV export writes the active sheet's values. XLSX import and export preserve basic cell formatting, formulas and multiple worksheets. Keep original workbooks. Unsupported features such as charts, macros, merged cells, complex formulas, date types and external references can be lost or changed. ODS is not supported. Range operations including CSV export and printing are capped at 200,000 cells. Use trusted files.

## Build from macOS arm64

Install Blood 0.0.26, Clang, Python 3, uv, Node.js and npm. Run `./build.sh` to install local dependencies, check and test both Blood packages, build WebAssembly, generate the embedded asset and compile all three executables. The cross builds use Blood's LLVM IR, Clang and Zig 0.15.2 for target libraries and linking.

Run `node test.cjs` with Google Chrome installed for browser tests. The sample screenshot and round-trip files go under `build/`. Third-party notices are in `dist/ThirdPartyNotices.txt`.
