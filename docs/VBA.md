# Inspect VBA source

Open **Developer → Visual Basic** or press **Alt+F11** on Windows or **Option+F11** on Mac. Pick a module or project. Select a procedure to jump to its source or a diagnostic to locate an issue. Press **Ctrl+F** on Windows or **Cmd+F** on Mac to find text in the current module. Use **Enter** or **F3** to advance, and hold **Shift** to go back. **Ctrl+G** or **Cmd+G** jumps to a line. **Esc** closes the search panel first, then returns to the worksheet.

The viewer is read-only. It never invokes a macro, executes a declared library routine, evaluates compiler directives, or changes Excel trust settings. It reads source text only. A successful parse does not establish that a project compiles, works in Excel, or is safe to run.

## Inputs

- Exported .bas, .cls, .frm and .vba text in UTF-8 or Windows-1252.
- .xlsm, .xlsb, .xlam and .xltm containers with a single internal VBA project relationship, or a raw file named vbaProject.bin.
- The project reader skips compiled data. Embedded modules support UTF-8 and selected Windows, Mac and DOS single-byte encodings. Protected projects, unsupported encodings and malformed containers can be refused. Limits include 32 MiB per project file, 8 MiB of decoded source and 256 modules. A single module is limited to 4 MiB and 250,000 tokens. Project analysis accepts up to 500,000 tokens across modules.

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
| class_module | True for class, document and form modules. Form and class designer headers are retained as metadata. |
| project | One link per local reference, with resolution status, target module and definition indices when known, candidate count and separate diagnostics |
| bindings | Local scopes, declarations, references and separate name-resolution diagnostics |

Project links distinguish local symbols, other modules, public declarations, ambiguous names and unresolved references. A class member can resolve through an explicitly typed variable or a predeclared instance. External projects and general chained member inference are outside this analysis.

Token and byte ranges use an exclusive end. Each expression has a root index and an array of nodes whose children are indices in the same array. Array subscripts and calls can have identical syntax. External libraries, Excel object model types and runtime values remain unresolved. Some statements, designer metadata and compiler directives are retained without complete grammar validation.

For [#Const](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/const-directive), `compiler_constant` holds the declared name. The parser retains the expression trees for compiler constants and [conditional compilation](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ifthenelse-directive) conditions. Each #ElseIf and #Else records the opening #If statement index in `directive_head`. The parser reads all branches, including those for other platforms.

The `compiler_arm` field identifies the nearest enclosing #If, #ElseIf or #Else for ordinary statements and nested #If directives. Explicit alternative branches begin with the same enclosing block stack. When alternatives introduce compatible headers followed by a common body, the first header owns that body. Other headers link to it via `shared_head` and share its `mate`. If separate branches end the same outer block, its first closing statement is `mate` and the rest appear in `alternate_ends`. Binding uses the representative header. The analysis does not evaluate compiler constants, infer an implicit alternative, or track correlations between separate directives. Incompatible explicit branch stacks produce a diagnostic. Compiler directive nesting is limited to 256 levels.

For file statements the optional `file_syntax` object records access mode, sharing mode, separator token indices and one role per expression. The parser distinguishes an omitted record number from a supplied expression. Input targets are write references and handle expressions are reads. The inspector never opens paths mentioned by a statement. The grammar uses Microsoft’s [Open](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/open-statement), [Get](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/get-statement), [Input #](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/inputstatement) and [Print #](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/printstatement) references.

Attribute statements keep the complete dotted name and one literal expression per value, including signed dispatch identifiers. The binder skips those metadata expressions. DefType statements store their letter intervals in `default_ranges`. A preceding unguarded default supplies a type to otherwise untyped variable, parameter and function declarations. An explicit As clause or type suffix takes precedence. Conditional DefType ranges are left unresolved. The binder does not create undeclared variables from these defaults.

Declare statements include `external_decl` with the Lib and optional Alias string values, their token indices and the PtrSafe flag. These fields are inert and do not verify whether the library, symbol or calling convention exists. Type suffixes on function names and parameters supply the declared type. The parser checks duplicate parameter names after removing suffixes and requires a non-optional final value parameter for Property Let and Property Set.

Local and project binding diagnostics flag missing required arguments, excessive positional arguments, unknown argument names and repeated parameter slots on directly resolved Sub, Function and Declare calls. Optional parameters and ParamArray tails are recognized. The checks skip conditional calls, ambiguous definitions, properties, array subscripts and unresolved receivers. They do not enforce type conversions, ByRef compatibility or default member semantics. Binding diagnostics remain separate from syntax diagnostics.

Explicit Call targets must be names, members or invocations. Erase has one expression per array target, each recorded as a write. Implements records a qualified interface name and type reference. Mid and MidB assignments record the destination, starting position, optional length and replacement as separate expressions. This analysis checks their syntax only. It does not determine argument types, verify that a variable is an array, or confirm an interface contract.

Loop statements expose `loop_syntax`. For a numeric For loop, `control_token` indexes the logical line and `initial`, `limit` and optional `step` index the statement’s expressions. A missing Step is distinct from Step 1. For Each uses `collection`. Do, Loop and While record the condition index, `condition_kind` (While or Until) and `position` (Before or After). An untested loop has no condition. Each variable in a comma-separated Next gets a separate closer.

An Exit statement’s `exit_block` identifies the nearest matching enclosing loop or procedure. For example, Exit For inside a Do nested in a For links to that For. Invalid exits have no target. The [loop fixture](../tests/vba/Loops.bas) demonstrates nested exits and multiple Next variables.

For Select Case, each Case statement has a `case_clauses` array. Each clause records its token span, kind (Value, Comparison or Range), comparison operator if present and index into the statement’s expressions. A range has an additional `upper` expression index. Case Else remains its own statement. The inspector checks clause structure without evaluating calls, testing overlaps or deciding which branch will run.

The parser tracks nested single-line If statements, colon-separated branches and block endings. It checks Option values, Exit scope, event calls and local label references. It reports implicit member access outside With, nested reuse of For control variables, malformed Wend endings, repeated terminal branches in the same compiler arm and module-only declarations inside procedures. Standalone statement snippets remain accepted for inspection. For statements such as On Error GoTo, Resume and computed GoSub, the targets array contains token indices into the logical line. Control transfers and handlers are never executed.

## Verification

```sh
blood test -k VBA --show-output
SHEETS_VBA_FIXTURE=build/Inspection.xlsm blood test -k "VBA CLI fixture generation"
python3 scripts/verify-vba.py --host "$(git config sheets.excelHost)"
```

The last check compares both packaged apps against the same seven exported modules and a generated two-module container. It checks procedure names, loop and Exit targets, cross-module links, syntax diagnostic locations, input file integrity and identical JSON output. It never launches Excel.

The grammar follows the Microsoft references for [Sub](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/sub-statement), [Property Get](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/property-get-statement), [Declare](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/declare-statement) and [conditional statements](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ifthenelse-statement).
