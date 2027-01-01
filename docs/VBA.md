# Inspect VBA source

Open **Developer → Visual Basic** or press **Alt+F11** on Windows or **Option+F11** on Mac. Pick a module or project. Select a procedure to jump to its source or a diagnostic to locate an issue. Press **Esc** to return to the original worksheet.

The viewer is read-only. It never invokes a macro, executes a declared library routine, evaluates compiler directives, or changes Excel trust settings. It reads source text only. A successful parse does not establish that a project compiles, works in Excel, or is safe to run.

## Inputs

- Exported .bas, .cls, .frm and .vba text in UTF-8 or Windows-1252.
- .xlsm, .xlsb, .xlam and .xltm containers with a single internal VBA project relationship, or a raw file named vbaProject.bin.
- The project reader skips compiled data. Embedded modules support UTF-8 and selected Windows, Mac and DOS single-byte encodings. Protected projects, unsupported encodings and malformed containers can be refused. Limits include 32 MiB per project file, 8 MiB of decoded source and 256 modules. A single module is limited to 4 MiB and 250,000 tokens.

## Command line

Run the packaged binary with a source file or project. On Mac, for example, use the following from the repository root.

```sh
dist/Sheets.app/Contents/MacOS/BloodySheets --parse-vba tests/vba/Invoice.bas > invoice.json
```

On Windows use `dist\Sheets.exe` with the same arguments and capture stdout. Exit code 0 indicates no syntax diagnostics, 1 indicates a recoverable syntax problem, and 2 indicates an input or output error. The JSON output contains one record per module.

| Field | Meaning |
|---|---|
| lex.lines | Logical lines containing tokens with original spelling, one-based physical line and column, and zero-based byte offsets into decoded UTF-8 source |
| lex.diagnostics | Lexical and syntactic issues with source locations |
| statements | Statement kind, name, declarations, parameters, expressions and links to enclosing and matching statements |
| procedures | Indices into statements for Sub, Function and Property entries |
| bindings | Local scopes, declarations, references and separate name-resolution diagnostics |

Token and byte ranges use an exclusive end. Each expression has a root index and an array of nodes whose children are indices in the same array. Array subscripts and calls can have identical syntax. External libraries, Excel object model types and runtime values remain unresolved. Some statements, designer metadata and compiler directives are retained without complete grammar validation.

## Verification

```sh
blood test -k VBA --show-output
SHEETS_VBA_FIXTURE=build/Inspection.xlsm blood test -k "VBA CLI fixture generation"
python3 scripts/verify-vba.py --host "$(git config sheets.excelHost)"
```

The last check compares both packaged apps against the same two exported modules and a generated two-module container. It checks procedure names, syntax diagnostic locations, input file integrity and identical JSON output. It never launches Excel.

The grammar follows the Microsoft references for [Sub](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/sub-statement), [Property Get](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/property-get-statement), [Declare](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/declare-statement) and [conditional statements](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ifthenelse-statement).
