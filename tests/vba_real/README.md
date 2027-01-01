# Business macros

Fifteen macros of the kind people keep in real workbooks, each with the
workbook it starts from and the cells it should leave behind. The native test
"Business macros in tests/vba_real leave the expected cells"
(`src/vba_real_tests.blood`) runs every folder through the Sheets interpreter
and fails on any difference.

**The expected values are unverified against Excel.** They were worked out by
hand from the VBA and Excel documentation while the Windows lab was
unavailable. `scripts/verify-vba-real.py` runs the same cases in desktop Excel
and reports each difference; `--write` records Excel's text in
`expected.txt`. Until that has been run, treat a passing case as "Sheets does
what we believe Excel does", not as measured parity.

| Folder | What it does | Dialogs | Verify script |
|---|---|---|---|
| 01_region_summary | Loops over data rows, totals each region in arrays, writes a new Summary sheet with formulas, number formats and bold headers | | runs |
| 02_dedupe_customers | Dictionary with vbTextCompare keeps the first spelling of each customer, counts and sums orders | | runs |
| 03_find_replace | Renames a customer on every sheet with `Replace(..., vbTextCompare)`, then `Cells.Replace` on a suffix; MsgBox reports the count | MsgBox | runs |
| 04_format_report | Fills relative formulas down, percent and currency formats, fill color, alignment, borders and AutoFit | | runs |
| 05_copy_open_rows | Finds or creates an Open sheet (`On Error Resume Next`), copies matching rows with `Rows(r).Copy Destination:=` | | runs |
| 06_userform_entry | A UserForm collects entries in a loop: validation MsgBox, ComboBox, CheckBox, OptionButton, `Unload Me`, QueryClose on the close box | MsgBox, form | by hand |
| 07_import_denied | Opens a CSV with `Open ... For Input` and cleans up with `Kill`; both fail with error 70 in the Sheets sandbox and are logged | | skipped |
| 08_class_invoices | Invoice class with a Collection of lines, Property Get/Let, `Err.Raise vbObjectError + n` and a `Resume` label | | runs |
| 09_aging_buckets | DateDiff against a fixed statement date, `Select Case` buckets, `Format$(date, "yyyy-mm")`, a date-formatted cell and `WorksheetFunction.Max` | | runs |
| 10_top_products | Reads a block into a Variant array, sorts it, writes the top 3 with `Offset`, `WorksheetFunction.Sum` and a percent | | runs |
| 11_threshold_flags | InputBox for a limit, flags rows, Yes/No MsgBox decides whether to highlight them | InputBox, MsgBox | runs |
| 12_clean_contacts | `WorksheetFunction.Trim`, `StrConv vbProperCase`, "Last, First" swaps, `Like "#"` digit filtering into phone numbers | | runs |
| 13_budget_variance | Budget against actual with SUM formulas, `Select Case True`, "n/a" for no budget, `#,##0;(#,##0)` and `0.0%` formats | | runs |
| 14_consolidate_months | Dictionary of arrays summed across monthly sheets onto a Total sheet added before the first | | runs |
| 15_payment_errors | `On Error GoTo` per row with `Resume` back into the loop, CDbl type mismatches and a custom `Err.Raise` | | runs |

## Files in a folder

- `*.bas`, `*.cls`, `*.frm` (with its `.frx`): the modules. The test runs `Main`.
- `input.txt`: the workbook before the run. A line without `=` starts a sheet;
  `A1=text` puts what a user would type in a cell of the latest sheet. Text
  after `=` is kept exactly, spaces included.
- `script.txt` (optional): one reply per line for the dialogs and forms the
  macro waits on, in order: `msgbox 6`, `input 250`, and on a UserForm
  `type txtName Ada`, `click cmdOK`, `pick cboRegion 2`, `clickform`, `close`
  (see `vba_drive` in `src/vba_userforms.blood`). Without a reply a MsgBox
  answers OK, an InputBox returns "" and an open form is closed.
- `expected.txt`: `key<TAB>value` lines. Keys are `Sheet!A1` (the cell's text
  as the grid shows it), `sheets` (sheet names in tab order), `dialogs`
  (prompts shown, joined with ` | `), `immediate` (Debug.Print output) and
  `error` (the run-time error number, `0` when the macro finishes).
- `known-gaps.txt` in this folder lists cases allowed to differ. It is empty.

## Checking the skipped cases by hand

- **06_userform_entry**: import `Entry.bas` and `EntryForm.frm` into a new
  workbook whose first sheet is named Entries with the headers from
  `input.txt` (convert the `.frm` to CRLF line endings first; Git stores it
  with LF). Run `Main` and follow `script.txt`; compare the sheet with
  `expected.txt`.
- **07_import_denied**: this case documents the Sheets sandbox. In Excel the
  same macro fails with error 53 or 76 (the file does not exist) instead of
  70, unless `C:\Data\prices.csv` exists.
