# Edit, inspect and run VBA

Open **Developer → Visual Basic** or press **Alt+F11** on Windows or **Option+F11** on Mac. Pick a module or project. Select a procedure to jump to its source or a diagnostic to locate an issue. Press **Ctrl+F** on Windows or **Cmd+F** on Mac to find text in the current module. Use **Enter** or **F3** to advance, and hold **Shift** to go back. **Ctrl+G** or **Cmd+G** jumps to a line. **Esc** closes the search panel first, then returns to the worksheet.

Opening Visual Basic never invokes a macro, executes a declared library routine or evaluates compiler directives. When the open workbook has a VBA project, Visual Basic shows that project for editing. A workbook without one gets a new project with ThisWorkbook and one document module per sheet, as in Excel. A file opened with **Inspect VBA Project** is shown read-only. A successful parse does not establish that a project compiles, works in Excel, or is safe to run.

## Edit code

Click in the code to place the caret, or drag to select. Double-click selects a word and triple-click a line. Type to insert text.

- **Enter** splits the line and keeps its indentation. **Tab** indents by four spaces and **Shift+Tab** outdents; with several lines selected they indent or outdent together.
- Arrows, **Home** (first non-blank character, then column 1), **End**, **Page Up** and **Page Down** move the caret, and **Shift** extends the selection. Ctrl+Arrow on Windows or Option+Arrow on Mac moves by word. Ctrl+Home and Ctrl+End, or Command+Up and Command+Down on Mac, go to the start and end of the module.
- **Ctrl+A**, **Ctrl+C**, **Ctrl+X** and **Ctrl+V** (Command on Mac) select all, copy, cut and paste through the system clipboard. **Ctrl+Z** undoes and **Ctrl+Y** or **Ctrl+Shift+Z** redoes (Command+Z and Command+Shift+Z on Mac). Each module keeps its own undo history of up to 500 steps while Visual Basic stays open. Typing in a row is one step.
- When the caret leaves a line, Sheets lists it the way the Visual Basic Editor does: keywords get their standard case (`end sub` becomes `End Sub`), common library names such as `Debug.Print` and `MsgBox` are cased, and names declared in the module take the case of their declaration. Strings and comments are left alone.
- Procedures and diagnostics update as you type. Modules over 64 KB are re-parsed when you leave the line or run code instead.
- The `Attribute` lines at the top of a module are shown in gray and can't be edited.

**Find and Replace.** Press **Ctrl+H** on Windows or **Command+Option+F** on Mac, or choose **Replace**, to open the Replace row under the search field. **Replace** changes the current match and moves to the next one. **Replace All** changes every match in the module as one undo step.

**Modules.** Under the module list, **Module** inserts a standard module (Module1, Module2, and so on), **Class** inserts a class module, and **Remove** deletes the selected standard or class module after you confirm. To rename a standard or class module, type a new name in the field above the code and press Enter. Names follow VBA rules: up to 31 letters, digits and underscores, starting with a letter, not a keyword, and not already used. ThisWorkbook, sheet modules and forms can't be removed or renamed.

Macro runs from the Macros dialog, **F5** and the Immediate Window use the code as edited, before you save. Editing marks the workbook unsaved.

## Record macros

**Developer → Record Macro** (or **View → Record Macro**) asks for a macro name, Macro1 by default, and an optional description. While recording, the status bar shows **Recording** (click it, or **Stop Recording** on the ribbon, to stop) and Sheets writes what you do as Excel's recorder does:

- Selecting cells becomes `Range("B2").Select`. With **Use Relative References** on it becomes `ActiveCell.Offset(1, 0).Range("A1").Select`, an offset from the active cell. The toggle can change while recording. Each selection change is its own `.Select` line, as in Excel. Selecting whole rows or columns becomes `Rows("3:3").Select` or `Columns("B:B").Select`.
- Typing a value or formula becomes `ActiveCell.FormulaR1C1 = "..."`, with formulas in R1C1 notation. An edit that changes several cells sets each one.
- Bold, Italic and Underline become `Selection.Font.Bold = True` and the like, Number Format `Selection.NumberFormat`, and clearing a range `Selection.ClearContents`.
- A font name or size becomes Excel's full `With Selection.Font` block (`.Name`, `.Size`, `.Strikethrough`, `.Superscript`, `.Subscript`, `.OutlineFont`, `.Shadow`, `.Underline`, `.TintAndShade`, `.ThemeFont`). A font colour becomes `With Selection.Font` `.Color` (or `.ColorIndex = xlAutomatic`) and `.TintAndShade = 0`. A fill becomes `With Selection.Interior` with `.Pattern = xlSolid`, `.PatternColorIndex`, `.Color`, `.TintAndShade` and `.PatternTintAndShade`, or `.Pattern = xlNone` for No Fill. A property that differs across the selection is left out of the block, so the replay never sets a mixed property to one value.
- Align Left, Center and Right, Top, Middle and Bottom, Wrap Text, the orientation buttons and Increase and Decrease Indent become Excel's `With Selection` block: `.HorizontalAlignment`, `.VerticalAlignment`, `.WrapText`, `.Orientation`, `.AddIndent`, `.IndentLevel`, `.ShrinkToFit`, `.ReadingOrder` and `.MergeCells`. Merge & Center, Merge Cells, Merge Across and Unmerge Cells add `Selection.Merge`, `Selection.Merge True` or `Selection.UnMerge` after it. Sheets centres only the top-left cell of Merge & Center where Excel centres every cell of the range; the merged cell looks the same.
- The ribbon border commands (All, None, Outside, Thick Box, Inside, Bottom, Top, Left, Right, Medium and Double Bottom) become `With Selection.Borders(xlEdgeBottom)` blocks with `.LineStyle`, `.ColorIndex = 0`, `.TintAndShade = 0` and `.Weight` for each edge they draw, and `Selection.Borders(xlEdgeLeft).LineStyle = xlNone` for each edge they remove, after `xlDiagonalDown` and `xlDiagonalUp` as Excel writes them.
- Inserting or deleting rows and columns becomes `Selection.EntireRow.Insert` or `Selection.EntireColumn.Delete`, or `Selection.Insert Shift:=xlDown, CopyOrigin:=xlFormatFromLeftOrAbove` and `Selection.Delete Shift:=xlUp` (xlToRight and xlToLeft for columns) when whole rows or columns are selected.
- Dragging a column or row border becomes `Columns("B:B").ColumnWidth = 15` in characters or `Rows("3:3").RowHeight = 30` in points. Both use absolute references, even with Use Relative References on. Taller, Shorter, Wider and Narrower become `Selection.RowHeight` or `Selection.ColumnWidth` when the selection spans just that row or column.
- Sort A to Z, Sort Z to A and the Sort dialog become `ActiveWorkbook.Worksheets("Sheet1").Sort.SortFields.Clear`, one `.SortFields.Add2 Key:=Range("B2:B5"), SortOn:=xlSortOnValues, Order:=xlAscending, DataOption:=xlSortNormal` for each level, and a `With ActiveWorkbook.Worksheets("Sheet1").Sort` block with `.SetRange`, `.Header`, `.MatchCase`, `.Orientation`, `.SortMethod` and `.Apply`.
- Data → Filter becomes `Selection.AutoFilter`; filtering by the selected cell's value becomes `ActiveSheet.Range("$A$1:$C$10").AutoFilter Field:=1, Criteria1:="East"`; Clear becomes `ActiveSheet.ShowAllData`. Choices in the filter drop-down lists are not recorded yet.
- Dragging the fill handle becomes `Selection.AutoFill Destination:=Range("A1:A10"), Type:=xlFillDefault`, then `Range("A1:A10").Select`. Auto Fill Options change the Type (`xlFillCopy`, `xlFillSeries`, `xlFillFormats`, `xlFillValues`, `xlFillDays`, `xlFillWeekdays`, `xlFillMonths`, `xlFillYears`). Fill Down and Fill Right become `Selection.FillDown` and `Selection.FillRight`.
- Copy and Cut become `Selection.Copy` and `Selection.Cut`; Paste becomes `ActiveSheet.Paste` at the selected destination; Paste Values, Paste Formats and Paste Formulas become `Selection.PasteSpecial Paste:=xlPasteValues, Operation:=xlNone, SkipBlanks:=False, Transpose:=False` and the like. Esc after Cut becomes `Application.CutCopyMode = False`. Sheets has no copy mode to end, so Esc after Copy records nothing.
- Replace All becomes `Cells.Replace What:="a", Replacement:="b", LookAt:=xlPart, SearchOrder:=xlByRows, MatchCase:=False, SearchFormat:=False, ReplaceFormat:=False, FormulaVersion:=xlReplaceFormula2` (`Sheets("Sheet2").Cells.Replace` for each other sheet it changed within the workbook), and Replace `ActiveCell.Replace`, because Sheets replaces in the whole sheet, as Excel does when one cell is selected. When Look in is set to values and a formula holds the text, Excel's Replace would change the formula too, so the changed cells are recorded one by one instead.
- Switching sheets becomes `Sheets("Sheet2").Select`. A new sheet becomes `Sheets.Add After:=ActiveSheet`, followed by `ActiveSheet.Name = "Sheet 3"` because Excel would name it differently. Home → Insert Sheet becomes `Sheets.Add`, which inserts before the active sheet. Renaming a sheet becomes `Sheets("Sheet1").Name = "Data"`. Sheets has no Delete Sheet command, so deleting sheets is not recorded.
- Use Relative References applies to every statement that uses the selection, including the `Key:=` and `.SetRange` ranges of a sort and the `Destination:=` of a fill.

Other commands are not recorded yet, among them the Format Cells dialog, cell styles, AutoFit, border colours, the filter drop-down lists, Transpose and the other Paste Special options, charts, tables and other objects. Stop Recording adds `Sub MacroN()` ... `End Sub` to a new standard module (Module1 when the workbook has none), creating the VBA project if needed. Later recordings in the session go to the same module. The macro then appears in the Macros dialog and Visual Basic and is saved with the workbook as .xlsm.

## Run macros

Open a macro-enabled workbook (.xlsm or .xltm) with File → Open. Sheets opens the grid and reads the VBA project, but runs nothing. With the default Trust Center setting a yellow bar reads **SECURITY WARNING Macros have been disabled.** Choose **Enable Content** to allow macros in this workbook until you close it or open another.

- **Developer → Macros**, **Alt+F8** on Windows or **Option+F8** on Mac, lists the public Sub procedures without parameters in standard modules (Macros in: This Workbook). Private procedures, Functions, procedures with parameters, class, form and document modules, and modules marked `Option Private Module` are left out. A name that appears in two modules is shown as `Module.Name`.
- **Run** runs the selected macro. If content is not yet enabled, a security notice asks first; **Enable Macros and Run** enables content for the session. **Step Into** starts the macro in break mode (see [Debug macros](#debug-macros)). **Edit** opens the Visual Basic viewer at the procedure. **Delete** is unavailable. **Cancel** or Escape closes the dialog. Up and Down choose a macro and Enter runs it.
- In Visual Basic, **Run Macro** or **F5** runs the Sub that contains the cursor. It works only for the open workbook's project, not for a file opened for inspection.
- A run-time error opens a **Run-time error 'N':** dialog with the description and line. Only **End** is available; Continue, Debug and Help are disabled.
- A macro runs in slices of 50,000 statements: the first when it starts, then one per timer tick, so the window stays responsive. A macro still running after its first slice shows a **Running macro** dialog. **Esc**, **Ctrl+Break** (Command+. on Mac) or **Stop** interrupts it with run-time error 18, as in Excel. The sheet shows the macro's changes when it pauses or finishes.
- MsgBox and InputBox wait for an answer. The macro pauses and Sheets shows the prompt with the buttons the style asks for (OK, OK/Cancel, Yes/No, Yes/No/Cancel, Abort/Retry/Ignore, Retry/Cancel). Enter picks the default button, including vbDefaultButton2 and 3. Escape or closing answers Cancel when the box has one, or OK when OK is the only button. InputBox starts with its default text; Cancel returns an empty string. This includes a MsgBox or InputBox inside a Function called in the middle of a larger expression (`x = Ask() + 1`). One limit remains: a dialog inside a class method, a property procedure, Class_Initialize, Class_Terminate or a default member does not wait. It returns the default button or text, and its prompt is listed after the run.
- A run stops after 5,000,000 statements with run-time error 18 and a note to check for an endless loop. Call depth is limited to 512.
- Cell changes from a macro apply to the workbook, mark it unsaved and undo as one step on each sheet they changed. Formatting changes are not part of that undo step. Changes made before a run-time error are kept, as in Excel.
- A macro-enabled workbook is saved as .xlsm with its VBA project, including edits made in Visual Basic.

### Events

Event procedures never run when a workbook opens, and never while content is disabled. After you enable content:

- **Workbook_Open** in the workbook's document module runs, then an **Auto_Open** macro if there is one. The document module is the one named by the workbook's `codeName` (ThisWorkbook by default). A macro you chose from the security notice runs after them.
- **Worksheet_Change(Target)** in a sheet's document module runs after you change cells on that sheet, by typing or another edit that records an undo step. Target covers the changed cells. Undo does not fire it. Changes made by a macro do not fire it either, so a handler that writes cells cannot call itself again.
- **Worksheet_SelectionChange(Target)** runs when the selection moves on the same sheet. Switching sheets does not fire it.
- **Workbook_BeforeSave(SaveAsUI, Cancel)** runs before Save, Save As and Save a Copy. SaveAsUI is True for Save As. Setting Cancel to True, or a run-time error in the handler, skips the save.

Events never start while another macro is running, in break mode or waiting for a dialog. A macro that sets `Application.EnableEvents = False` turns them off until a later macro turns them on again. The setting lasts for the session and is not saved with the file. Target is a Range, so a handler can read `Target.Address` and `Target.Value`. Sheet modules are matched to sheets by `codeName`, or as Sheet1, Sheet2, … in tab order when the file has none. Each event starts a fresh run, so module-level variables do not keep their values between events.

### UserForms

A macro can show the workbook's UserForms. `UserForm1.Show` draws the form over the workbook at its designer size, with each control at its designer position, and the macro waits on that line until the form is hidden or unloaded, as a modal form does in Excel. While it waits:

- Typing in a TextBox or an editable ComboBox changes its Text and raises its Change event on every edit. A password box shows its PasswordChar.
- Clicking a CommandButton raises Click. Enter presses the Default button and Escape the Cancel button. Without a Cancel button Escape closes the form.
- Clicking a CheckBox or ToggleButton flips it. Clicking an OptionButton turns off the others in its frame and GroupName. Both raise Change then Click.
- A ComboBox list drops down from its arrow. A ListBox shows the rows that fit. Choosing a row raises Change then Click; in a MultiSelect ListBox it toggles the row's Selected state.
- Clicking the form surface raises UserForm_Click. The close box, or closing the window, raises UserForm_QueryClose(Cancel, CloseMode = vbFormControlMenu). If Cancel stays False, the form unloads and UserForm_Terminate runs.

Each event procedure runs as its own step of the macro, so a MsgBox or InputBox in a Click handler waits too. Breakpoints in event procedures stop there. A run-time error or `End` in an event procedure stops the whole macro, and its error dialog names the event's line. Esc or Stop while the form waits resets the macro and closes its forms without running more code.

From code:

- The form module's name is its default instance, loaded when first used; `Dim f As New UserForm1` makes another one. `Load`, `Unload`, `Me.Hide`, `Show` and `Show vbModeless` work. Loading raises UserForm_Initialize, Show raises UserForm_Activate, and `Unload` raises QueryClose (CloseMode = vbFormCode) and Terminate. After `Unload UserForm1`, the next use of `UserForm1` loads a fresh copy from the designer.
- Form members: Caption, Name, Tag, Visible, InsideWidth, InsideHeight, Width, Height (approximate border), Left, Top, BackColor, ActiveControl, Controls (Count, Item by name or index, For Each) and each control by name (`Me.txtName`, `UserForm1.txtName`, or just `txtName` inside the form).
- Control members: Value, Text, Caption, Name, Enabled, Visible, Locked, Tag, ControlTipText, GroupName, TabIndex, TabStop, Default, Cancel, Left, Top, Width, Height, BackColor, ForeColor, MaxLength, MultiLine, PasswordChar, ColumnCount, MultiSelect, Style, RowSource, ControlSource, Font (Name, Size, Bold, Italic, Underline), SetFocus and Parent. ListBox and ComboBox add AddItem (with an index), RemoveItem, Clear, ListCount, ListIndex, List (as an array or `List(row, column)`), Column, Selected, ListRows and TopIndex. Setting RowSource fills the list from a worksheet range.
- Setting Text, Value or ListIndex from code raises Change (and Click for lists, check boxes and option buttons) at once, inside the statement, as Excel does. `TypeName(txtName)` is "TextBox" and `TypeOf c Is MSForms.OptionButton` works.

A macro run without a window (the command line and the Immediate Window) cannot wait: Show raises Activate and returns at once, as if the user had hidden the form, and the form is listed with the run's dialogs.

Limits: forms are always modal in the app (vbModeless returns at once and the form closes when the macro ends); Enter, Exit, BeforeUpdate, AfterUpdate, KeyDown, KeyPress, MouseDown and DblClick events are not raised by the app (DblClick only in scripted runs); ControlSource does not link a control to a cell; MultiPage, TabStrip, Image, SpinButton and ScrollBar controls are drawn as placeholders; Tab does not move focus between controls; list boxes do not scroll; the drawn fonts and frame borders approximate Windows Forms. The event order above follows the Microsoft Forms documentation and has not been compared with desktop Excel. The form runtime is in `src/vba_userforms.blood` and the window in `src/macro_userform_view.blood`.

### Debug macros

Visual Basic is also the debugger for the open workbook's project.

| Key | Action |
|---|---|
| F9, or a click on the line number | Toggle a breakpoint on the cursor line or the clicked line |
| F8 | Step Into. When no macro runs, starts the Sub at the cursor in break mode |
| Shift+F8 | Step Over |
| Ctrl+Shift+F8 (Command+Shift+F8) | Step Out |
| Ctrl+F8 (Command+F8) | Run to Cursor. When no macro runs, starts the Sub at the cursor |
| F5 | Continue, or run the Sub at the cursor |
| Esc, Command+. | Stop: reset the paused macro without running more code |

Click a code line to place the cursor. In break mode the line about to run is yellow with an arrow, and breakpoints are dark red. Under the code, **Locals** lists the current procedure's parameters, function result and variables with their values and types, **Watches** evaluates expressions you add in the current procedure after every step, and **Call Stack** lists the running procedures, innermost first. Breakpoints and watches last until the workbook closes. While a macro is paused, Back to Sheet is refused; continue or stop it first.

The debugger steps through Sub calls and through Functions and Subs of standard and form modules wherever they are called, including in the middle of a larger expression (`x = Total(a) + 1`, `If Ok(a) Then`, `Show Total(a)`). Step Into enters such a call; Step Out and Step Over from its last line return to the calling line, and the next step finishes that statement (or enters its next call). When the call returns, the statement continues where it was: the variables and properties it had read, the calls it had made (built-in ones such as Rnd included), its answered dialogs and the objects it had created with New are not read, called or shown again. Only operators such as `+` and `&` are recomputed from those values. A breakpoint on the calling line stops once. Class methods (`obj.Total(a)`), property procedures, Class_Initialize, Class_Terminate and default members still run to completion inside their statement: their breakpoints do not stop, Step Into goes over them and their locals are not shown. A run without breakpoints, stepping or dialogs that wait (a scripted or headless run) calls all of these natively. A watch that calls a procedure runs it. Sheets has no Set Next Statement, no editing during break mode and no Debug button on the run-time error dialog.

### Immediate Window

In Visual Basic choose **Immediate**, or press **Ctrl+Shift+G** on Windows or **Control+Command+G** on Mac. (Ctrl+G and Command+G go to a line in this viewer.) The window lists Debug.Print output from recent runs. Type `? expression`, `Print expression` or a single statement and press Enter or **Run**. Each line runs as a temporary Sub in a fresh copy of the project, so module-level variables start empty every time. Procedure headers and Public or Private declarations are refused. Lines can call the workbook's procedures, so a workbook with a project asks you to enable content first.

### Trust Center

**File → Options** on Windows or **Settings** on Mac, then **Trust Center Settings…**:

| Setting | Effect |
|---|---|
| Disable all macros with notification (default) | Shows the message bar. Running a macro needs Enable Content or the security notice. Enabling runs Workbook_Open and Auto_Open. |
| Disable all macros without notification | No bar. Macros and project code in the Immediate Window cannot run. |
| Enable macros for this session only after prompt | Asks when a workbook with macros opens. Enable Macros runs Workbook_Open and Auto_Open; otherwise nothing runs until you choose a macro. |

Four separate checkboxes, all off by default, let macros read and write files, start processes with Shell, use the network and call native libraries through Declare. Enabling content never turns them on. While one is off, a macro that tries it stops with run-time error 70, **Permission denied**, and names the blocked capability. The interpreter does not perform these operations yet. Allowing file access changes the error to 75 (Path/File access error), Shell to 5 and Declare calls to 453. The interpreter has no network operations, so that setting is reserved. Settings are saved with the other preferences on this computer. **Restore Defaults** in Options also resets them.

`CDec` makes a Decimal Variant (VarType 14): a 96-bit integer with up to 28 decimal places, as in Excel. `+`, `-`, `*` and `/` with a Decimal operand give a Decimal with 28 or 29 significant digits, rounded half to even, and a result too large raises run-time error 6. `\`, `Mod` and `^` still convert it to Long or Double.

The interpreter covers the core VBA language, Collection, Dictionary, class modules and UserForms, and much of the Excel object model: Application, Workbooks, Worksheets and Sheets, Range and Cells (Value, Formula, NumberFormat, Font, Interior, Borders, Find, Replace, Sort, Copy, SpecialCells, End, Offset, Resize, CurrentRegion and more) and WorksheetFunction. A member outside it stops the macro with run-time error 438. Borders keep each cell's four edges with the grid's weights (thin, medium, thick and double): `Borders(xlEdgeBottom)` and the other edges act on the range's outline, xlInsideVertical and xlInsideHorizontal on the lines between its cells, and `Borders` alone on every edge. Each edge keeps its colour: `Color`, `ColorIndex` (the 56-colour palette, or xlColorIndexAutomatic), `ThemeColor` and `TintAndShade` set and read it, and setting one on an edge without a line draws a thin line, as in Excel. Dash styles are not kept (a dashed line draws as thin) and diagonals are ignored. HorizontalAlignment sets and reads xlGeneral, xlLeft, xlCenter and xlRight. Range.Replace treats `*` and `?` as wildcards and `~` as quoting, like the Find dialog, and ignores SearchFormat and ReplaceFormat.

`ActiveSheet.Shapes` (or any worksheet's) lists the sheet's pictures, shapes and text boxes: Count, `Shapes(1)`, `Shapes("Name")` and `Shapes.Item(...)` (names ignore case), and For Each. `Shapes.AddShape(msoShapeRectangle, Left, Top, Width, Height)` adds a rectangle, and msoShapeRoundedRectangle, msoShapeOval and msoShapeRightArrow work the same way. Other AutoShape types stop with error 5. `Shapes.AddTextbox(msoTextOrientationHorizontal, ...)` adds a text box. A Shape has Name, Left, Top, Width and Height (in points from the top-left of A1, all writable), Type (msoAutoShape, msoTextBox, msoPicture or msoLine), Delete, `TextFrame2.TextRange.Text` and `TextFrame.Characters.Text`. A missing name or index stops with error -2147024809, as in Excel. A macro's shape changes undo in the same step as its cell changes. `Shape.ZOrder msoBringToFront` (msoSendToBack, msoBringForward, msoSendBackward) changes the drawing order and `ZOrderPosition` reads it; `Rotation` (degrees, clockwise) and `IncrementRotation` turn a shape; `Flip msoFlipHorizontal` or `msoFlipVertical` flips it; `Visible` reads and sets msoTrue or msoFalse. `Shapes.Range(Array("A", "B"))` (names or indices) returns a ShapeRange with Count, Item, ZOrder, `Group` (which returns the new group, Type msoGroup) and `Ungroup`; `Shape.Ungroup` on a group returns a ShapeRange of its members. Protected sheets and locked objects refuse changes. Charts, groups in groups, fills, lines, `Shapes.AddPicture` and `Characters(Start, Length)` are not supported yet. The code is in `src/vba_excel_shapes.blood`, and these members have not been compared with desktop Excel.

Form controls: `ActiveSheet.Buttons`, `CheckBoxes`, `OptionButtons`, `DropDowns`, `ListBoxes`, `Spinners`, `ScrollBars`, `GroupBoxes` and `Labels` have Count, `Buttons(1)`, `Buttons("Name")`, For Each and `Add(Left, Top, Width, Height)`. `Shapes` counts and lists them after the drawing objects, so `Shapes("Button 1")` works. A control has Name, Caption (or Text), OnAction, Value (xlOn, xlOff or xlMixed for check boxes and option buttons, the item number for lists, the value for spinners and scroll bars), ListIndex, LinkedCell, ListFillRange, ListCount, `List(i)`, Min, Max, SmallChange, LargeChange, DropDownLines, Left, Top, Width, Height, Type (msoFormControl), FormControlType and Delete; `Shape.ControlFormat` returns the same members. Setting Value writes the linked cell, as a click does, and a macro's control changes undo in the same step as its cell changes. When a control's click runs a macro, `Application.Caller` returns the control's name; otherwise it returns Error 2023. The code is in `src/vba_excel_controls.blood`; it has not been compared with desktop Excel.

`Range("B2").AddCommentThreaded "Text"` starts a threaded comment on the range's first cell (error 1004 if it already has a comment or a note), and `Range.CommentThreaded` returns it, or Nothing. A CommentThreaded has `Text` (read, or `.Text "New"` to change it), `Author.Name`, `Date` (Excel's UTC `dT` text), `Resolved` (read and write, on the first comment), `Replies` with Count, `Replies(1)` and For Each, `AddReply "Text"` (returns the reply), `Parent` and `Delete` (the first comment deletes the thread, a reply only itself). `ActiveSheet.CommentsThreaded` has Count, `CommentsThreaded(1)` in row order and For Each. New comments carry the Options user name, and a macro's thread changes undo in the same step as its cell changes. Legacy `Range.Comment` and `AddComment` (notes) are not supported yet. The code is in `src/vba_excel_threads.blood`; it has not been compared with desktop Excel.

[Fifteen business macros](../tests/vba_real/README.md) (summary sheets, Dictionary de-duplication, find and replace across sheets, report formatting, copying filtered rows, a UserForm data-entry loop, error-handled imports, class-based invoices, date aging buckets and more) run in the test suite with the cells they should leave behind. Those expected values were worked out by hand and have not been verified against desktop Excel yet; `scripts/verify-vba-real.py` measures them on the Windows lab.

## Inputs

- Exported .bas, .cls, .frm and .vba text in UTF-8 or Windows-1252.
- .xlsm, .xlsb, .xlam and .xltm containers with a single internal VBA project relationship, or a raw file named vbaProject.bin.
- The project reader skips compiled data. Embedded modules support UTF-8 and selected Windows, Mac and DOS single-byte encodings. Protected projects, unsupported encodings and malformed containers can be refused. Limits include 32 MiB per project file, 8 MiB of decoded source and 256 modules. A single module is limited to 4 MiB and 250,000 tokens. Project analysis accepts up to 500,000 tokens across modules.

## Macro-enabled workbooks

Open an .xlsm, .xltm or .xlam file and it opens as a workbook. **Developer → Visual Basic** then shows its project. Save As offers .xlsm first for a workbook with a VBA project. If you haven't edited the code, the project is saved unchanged, byte for byte, as `xl/vbaProject.bin`. The save also keeps its relationship, any signature parts, the `codeName` attributes that bind ThisWorkbook and the sheet modules, customUI ribbons and ActiveX control parts. Templates and add-ins are saved as macro-enabled workbooks.

If you save such a workbook as .xlsx, Sheets shows Excel's warning first: "The following features cannot be saved in macro-free workbooks". Choose No to keep the project, then pick .xlsm. Choose Yes to write the file without its project and signatures. Save a Copy keeps the project in the open workbook. Sheets refuses to save Excel 4.0 macro sheets as .xlsx.

UserForm designers are read from the project: each form's storage (the `\x03VBFrame` header text, the `f` FormControl stream, the `o` control data and an `iNN` storage per Frame, per [MS-OFORMS](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-oforms/)) gives the form's caption and client size and each control's type, name, position, size, caption, value, group, tag, tip text, visibility, Enabled and Locked state, Default and Cancel flags, column count, list style and font (name, size, bold, italic, underline). Labels, TextBoxes, CommandButtons, CheckBoxes, OptionButtons, ToggleButtons, ComboBoxes, ListBoxes and Frames are read; Image, SpinButton, ScrollBar, TabStrip and MultiPage controls are listed by name and position only. An exported `.frm` opened for inspection reads its `.frx` from the same folder. The designer bytes are kept as read, so saving after code edits keeps every form storage byte for byte (`src/vba_forms.blood`). The binary layout follows the specification and was cross-checked with the oletools `oleform` parser; it has not yet been compared with a form saved by desktop Excel.

After you edit the code, the save writes the project with the writer in `src/vba_writer.blood`. `vba_project_update` takes the full module list. It keeps the references, PROJECT properties and designer storages, writes changed text, adds and removes standard and class modules in the dir stream, the PROJECT stream and PROJECTwm, and renames them. Each module is stored as source compressed per MS-OVBA 2.4.1 in a new compound file. The SRP caches are dropped and `_VBA_PROJECT` is written with version 0xFFFF, so Excel recompiles the modules instead of running stale p-code. Changing the project inside an .xlsm also removes its signature, which no longer matches.

A workbook that had no project gets one from `vba_project_new`: PROJECT, PROJECTwm, `VBA/dir` with references to stdole and the Office library, `VBA/_VBA_PROJECT` and one stream per module. The save adds the `vbaProject.bin` part, its relationship and content type, and the `codeName` attributes that bind ThisWorkbook and each sheet to its document module. New projects use code page 1252, so code with characters outside Windows-1252 can't be saved into them.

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
python3 scripts/verify-xlsm.py
python3 scripts/verify-vba.py --host "$(git config sheets.excelHost)"
```

The second-to-last check is `python3 scripts/verify-xlsm.py`, covered in the [macro-enabled workbook check](../tests/README.md#verify-macro-enabled-workbooks). The last check compares both packaged apps against the same seven exported modules and a generated two-module container. It checks procedure names, loop and Exit targets, cross-module links, syntax diagnostic locations, input file integrity and identical JSON output. It never launches Excel.

The grammar follows the Microsoft references for [Sub](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/sub-statement), [Property Get](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/property-get-statement), [Declare](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/declare-statement) and [conditional statements](https://learn.microsoft.com/en-us/office/vba/language/reference/user-interface-help/ifthenelse-statement).
