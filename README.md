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

Large workbooks have their own benchmarks: 200,000 × 20 values, 50,000 chained formulas, fill-down, sort and save. Run them with `blood bench -k large`. [Numbers and remaining bottlenecks →](docs/PERFORMANCE.md)

## 🧮 Give it a workout

Open a CSV, TSV, simple XLSX, Excel 97-2003 XLS, Excel Binary XLSB or OpenDocument (.ods) spreadsheet. Or click **Example** for a budget you can edit right away.

| Try this | Formula |
|---|---|
| Total open orders in the East | `=SUMIFS(C1:C5,A1:A5,"East",B1:B5,"Open")` |
| Count distinct regions | `=ROWS(UNIQUE(A1:A5))` |
| Add the three largest orders | `=SUM(LARGE(C1:C5,{1,2,3}))` |

**[34,015 formula results compared with Microsoft Excel for Windows](tests/README.md)** across the fixtures. For comparison, LibreOffice Calc 26.8 matches 40% of the Excel results these fixtures run on it, or 78% of the formulas that don't use ARRAYTOTEXT ([details](tests/README.md#compare-the-fixtures-with-libreoffice-calc)). Use a space to intersect ranges, as in `=SUM(A1:B4 B2:C5)`. Parenthesized unions can include multiple areas, as in `=INDEX((A1:B4,D1:E4),2,1,2)`.

Use `=@C1:C5` for the cell in column C on the formula’s row. Some Excel files store implicit intersection without an explicit operator. Sheets recognizes direct multi-cell ranges, SEQUENCE and selected INDEX formulas in legacy cells. Ambiguous legacy expressions can still differ.

The [function inventory](tests/functions.md) lists the supported and missing functions separately.

- **Edit** with F2. Type `=SU` and click the SUM suggestion. The current argument turns bold green as you move the caret through a formula, including inside nested functions. After the opening parenthesis, drag from A1 through B1 to insert the reference. Type `,D1)` to finish. References in the formula bar have colored underlines that match their grid outlines. Select part of a formula or place the caret where an operand belongs to pick a replacement cell, range, row or column, including on another sheet. The remaining formula stays in place. F4 cycles the reference at the caret or both ends of a range through absolute and mixed references. It also toggles anchors on whole rows, columns and spill references.
- **Formulas → Watch Window** monitors cells on visible sheets. Select a range and choose Add Watch. Click a sheet or address to jump to it. Watch addresses survive an XLSX save, row and column changes, and Undo.
- **Evaluate Formula** shows the steps that produced the selected result. Use Enter to advance, Left Arrow to go back, and Escape to close. It checks against the displayed result and omits intermediate steps after 255. Protected formulas remain hidden.
- **Data → Group Rows or Group Columns** opens the outline controls. Select a rectangle, choose Group, then use Level 1 to collapse the details and higher levels to reveal them. Ungroup removes one level. Clear Outline removes the groups for that axis. The ribbon supports up to eight levels. Expanding an outline can also show manually hidden details.
- **Error Checking** finds calculation errors, numbers stored as text, empty local references, two-digit text dates, inconsistent formulas, omitted cells and unlocked formulas. Click the green corner or amber badge for available repairs. Expanding a formula range is limited to simple aggregates with one range. Saved workbooks keep ignored warnings.
- **Move charts** by dragging the chart or drag the lower right handle to resize. Supported charts snap to visible cells. Use Chart Design → Size and Position for exact cell bounds. Locked and unsupported anchors stay unchanged.
- **File → Options** on Windows (Alt+F, T) or **Settings** on Mac (Command+comma) saves the direction Enter moves, formula suggestions, argument tips, reference highlighting, initial sheet count and default zoom. Sheet count and zoom apply to new blank workbooks. **Trust Center Settings** holds the macro setting and the separate file, process, network and native library permissions for macros.
- **Reference colors** match the formula and its cells as you type. Try `=SUM(Orders[Units],Costs,A7#,C2:C5)` with a local table, a static name and a spilled formula.
- **Place on This Sheet** adds a linked chart beside your data. Select a chart and use Ctrl+D or Command+D to duplicate supported charts with independent formatting. Press Delete to remove a selected, independently owned chart. Protected, shared and primary report charts stay in place. Embedded charts preserve neighboring images and drawing shapes.
- **Formula suggestions** include functions, visible range names, named LAMBDAs and table columns. Press Up or Down to change the choice, then Tab to accept. Enter commits the cell.
- **Formulas → Trace Precedents** and **Trace Dependents** draw arrows for direct references on this sheet. Click again to trace another level. Remove Arrows clears the view. Ctrl+[ and Ctrl+] select related cells. Use Command on Mac. Add Shift to include indirect references. The display is limited to 128 arrows.
- **General format** recognizes US dates and times, currency, percentages, scientific notation and mixed fractions. Use Text to keep leading zeros.
- **Name Box** beside the formula bar accepts references, including `Orders[Cost]` and `D1#`. Select a range, type an unused name and press Enter to define a workbook name. Choose a name from the dropdown to jump to it.
- **Go To Special** selects constants or formulas by type, blanks, visible cells, notes, row and column differences, or same-sheet precedents and dependents. Dependency selection follows explicit references, static named ranges, tables and spills.
- **Text** format preserves leading zeros and formulas entered as text. An initial apostrophe also forces literal input. General cells retain logical values and classic errors as typed constants. Like Excel, saving turns a transient `#GETTING_DATA` into `#N/A` on disk.
- **Enter data** with Tab to move across the selected cells or Enter to move down. Hold Shift to reverse direction. Escape cancels the draft. Press Ctrl+Enter on Windows or Command+Enter on Mac to fill all selected cells and adjust relative references. Undo reverses the fill in one step.
- **Select** by dragging. Drag the right edge of a column header or the bottom edge of a row header to resize. Drag across column letters or row numbers to select whole columns or rows. When a formula expects a reference, the same gesture inserts a range like `B:D` or `3:5`. Clear visits only populated cells, even for whole columns. Clear, Bold and Fill each undo in one step across all selected ranges. The limit is 200,000 populated cells for Clear and 200,000 selected cells for copy and formatting. Shift extends a selection. Command-click or Ctrl-click adds another rectangle for Bold, Highlight or Clear. Right-click shows cell actions in the toolbar. Drag the lower-right handle down or right to fill. Scrolling moves the viewport independently of the selection.
- **AutoSum** with Alt+= on Windows or Command+Shift+T on Mac. Select a blank cell below or to the right of a run of numbers, or select the range to total. Formulas also offers Average, Count Numbers, Min and Max. Ctrl+D and Ctrl+R (Command on Mac) fill down and right.
- **Selection totals** appear on the status bar on Home, View, Formulas and Page Layout. Click Average, Count and Sum to switch to Numerical Count, Min and Max. Hidden rows are excluded, and overlapping selections count once.
- **Clear Formats** under Home → Alignment resets direct cell styles and number formats while retaining data, formulas and conditional rules. Borders, alignment, number formats and Clear Formats work across nonadjacent areas with one Undo per command.
- **Hide rows or columns** from Home → Cells → Hide & Unhide or by right-clicking selected headers. Use Ctrl+9 for rows or Ctrl+0 for columns on Windows. Use Command on Mac. To unhide, select across the gap and choose Unhide or add Shift to the shortcut. Hide up to 100,000 rows per action. Visibility is saved to XLSX. Undo and Redo group a hide or unhide action across selections. Each completed resize drag takes one Undo step.
- **Zoom** with the minus and plus buttons on View or at the bottom right. Click the percentage to reset to 100%. Zoom ranges from 60% to 200% and lasts for the current session on each sheet. Page Up and Page Down still move through rows.
- **Quick Access** has Save, Undo and Redo above the ribbon. Choose **Customize** to pin up to five commands. Pins are saved locally. On Windows use Alt+1 through Alt+4 for Save, Undo, Redo and Quick Access, then Alt+5 through Alt+9 for pins. Open its menu for Save a Copy, print and export commands. In File → Open on Windows or File → Open Recent on Mac, pin workbooks you want to keep in a list of up to 20 local paths. Clear removes unpinned history. Opening or replacing a workbook with unsaved changes offers Save, Don’t Save and Cancel.
- **Edit in place** by double-clicking a cell or pressing F2. Press Alt+Enter on Windows or Option+Enter on Mac for a line break. Enter commits the edit and Escape cancels it.
- **Copy formatting** by selecting the source, clicking Home → Format Painter and dragging over the destination. To use the keyboard, move to the destination and press Enter. Escape cancels.
- **Rename a sheet** from Home → Cells → Rename Sheet. Sheets updates direct formula references, defined names and supported table, PivotTable and chart sources. References built from text, for example with INDIRECT, need separate review.
- **Hide a sheet** from Home → Cells → Hide & Unhide. Unhide Sheet lists ordinary hidden sheets. Excel’s VeryHidden sheets stay hidden.
- **Home → Font** changes typeface, size, emphasis and colors. Use Ctrl+I, Ctrl+U or Ctrl+5 for italic, underline or strikethrough. Use Command on Mac. The preview supports Arial, Times New Roman and Courier New. Other imported fonts and theme colors may use a display fallback.
- **Current region** selects connected records with Ctrl+Shift+8 or Command+Shift+8. Press Ctrl or Command with the apostrophe key to draft the formula above. Add Shift to use its calculated value.
- **Static timestamps** use Control+semicolon for dates on both platforms. For time use Command+semicolon on Mac or Ctrl+Shift+semicolon on Windows. Confirm the entry to store a numeric date or time.
- **Format Cells** opens with Ctrl+1 or Command+1. Preview changes across Number, Alignment, Font, Border, Fill and Protection. Only settings you change apply to the selected cells. Undo reverses the group. The editor uses the existing format codes and font choices.
- **Wrap Text** from Home → Alignment and choose Top, Middle or Bottom. Row height estimates wrapped lines. Manual heights and merged cells keep their height. The grid draws up to 30 lines per cell.
- **Switch sheets** with the arrows next to the tabs, Ctrl+Page Up or Ctrl+Page Down on Windows, or Option+Left or Option+Right on Mac. Shift+F11 or **+** adds a worksheet at the end.
- **Pick a reference on another sheet** by typing `=SUM(`, switching tabs and dragging over cells or headers. Release to return to your formula, then type `)`. Escape cancels the pick.
- **Go To** with F5, Ctrl+G, Command+G or the address button beside the formula bar. Enter a cell, a name, a table, a sheet reference like `'May Sales'!B2:D7`, whole columns like `B:D`, whole rows like `3:5`, or several areas like `A1,C3:E8` on one sheet.
- **Find** with Ctrl+F or Command+F. Search displayed values on the current sheet, or turn on Workbook, Formulas, Match Case or Whole Cell. Choose By Rows or By Columns, then Find All for a clickable list. Use `*` and `?` as wildcards, and `~*` or `~?` to match them literally. F3 repeats the search. Shift+F3 or **fx** beside the formula bar opens **Insert Function**: search by name or description, pick a category, read the argument hint and insert the call.
- **Replace** from Home → Find → Replace, Ctrl+H on Windows or Command+Option+F on Mac. Choose Within Sheet or Within Workbook. Turn on Formulas to include formula expressions. Replace edits the selected cell. Workbook Replace All groups visible-sheet changes into a single undo step. Hidden tabs are skipped. Protected sheets and failed validation can block a replacement. Enter an empty replacement to remove matching text. Edit table headers separately.
- **Paste Special** is on Home and the right-click toolbar. Use Ctrl+Alt+V on Windows or Command+Option+V on Mac. Choose Values, Formats, Formulas, Transpose Values or Skip Blanks. **Notes** replaces just the legacy notes, clearing a destination note if its source has none. Normal Paste includes supported notes and links. Copying a note or moving it to another worksheet creates a plain-text note with the original author. **Validation** copies supported input rules, prompts and alerts while adjusting formula references. It leaves destination values and formats alone. Within Sheets you can also paste linked references, column widths, formulas or values with number formats, all except borders, or transposed formulas and styles. Use Operation to add, subtract, multiply or divide. Within a workbook, ordinary paste includes cell formatting. Formats leaves cell contents alone. Formulas copies formulas and constants while keeping destination formats. Undo reverses all cells in a paste together. Ctrl+Shift+V or Command+Shift+V pastes values directly. Values uses calculated results copied in Sheets and rejects external formula text beginning with `=`. Copy a rectangle or aligned areas like `A1:A5,C1:C5`. Gaps close in worksheet order. Relative references move from each original source cell. Paste into a cell or multiple non-overlapping selections sized in whole multiples of the source. For irregular selections, paste within the workbook keeps gaps untouched. Other applications receive gaps as empty fields. Cut waits for a valid ordinary paste, including on another tab. Press Esc to cancel. Undo from a participating sheet reverses the move and its formula updates together. If a newer edit blocks the move, undo that edit first. The selection and its gaps must fit within 200,000 cells.
- **Workbook Info** displays the saved location, size, sheet counts and protection state. Use Copy Path or open the file location in the native file manager.
- **File** lives in the macOS menu bar. On Windows and Linux, click the **File** tab or press Alt+F. Press Escape to return to the grid.
- **Print** with ⌘P or Ctrl+P. Choose **Print Selection** for the highlighted cells or **Entire Workbook** for visible worksheets. Disjoint areas start on separate pages. Page Layout saves print areas, repeating titles, paper, margins, orientation, headings and gridlines per worksheet in XLSX. Browser preview repeats top rows and fits the columns to the page. The browser controls final pagination.
- **Save** as XLSX to keep formulas and sheets, as XLS for Excel 97-2003 or as OpenDocument (.ods), which keeps values, formulas and cell formatting but drops charts and other newer features. Choose **Save a Copy** under File → Save As on Windows or directly in File on Mac to write an XLSX without switching workbooks or clearing unsaved changes. CSV and TSV export the active sheet’s values.

### ⚠️ Keep your originals

An unchanged XLSX saves byte for byte. Sheets expands supported shared formulas using their relative references and detaches a group when edited. It removes stale calculation chains so Excel can rebuild them. Unsupported groups remain untouched and can prevent a save if edited. Before overwriting an XLSX, Sheets keeps a numbered copy beside it, such as `Budget.xlsx.backup-1.xlsx`. Editing cells, changing bold or fill, and adding tabs now update the original XLSX archive. Sheets keeps unrelated parts, including embedded charts. Some XML layouts are unsupported. If Sheets cannot safely apply an edit, the save can fail. Keep your originals.

Use `=SORT(A1:D5,{1,3},{1,-1})` to sort rows by the first column ascending and the third descending. Use `=FILTER(A1:D5,{1,0,1,0})` to keep the first and third columns, or `=UNIQUE(A1:D5,TRUE,TRUE)` to return columns occurring exactly once.

Sheets supports standard dynamic array metadata for SEQUENCE, SORT, FILTER, UNIQUE, TAKE, DROP, CHOOSECOLS, CHOOSEROWS and TRANSPOSE. If a nested formula fails to calculate, unrelated edits and formatting preserve its original array and cached results in the XLSX. Sheets may still display an error or blank results until Excel recalculates. Other metadata layouts or array expressions may not round-trip.

Use [Developer → Visual Basic](docs/VBA.md) to edit macro source and add or remove modules. Open an .xlsm workbook to [run its macros](docs/VBA.md#run-macros) from **Developer → Macros** (Alt+F8 on Windows, Option+F8 on Mac) after you enable content, step through them in the [Visual Basic debugger](docs/VBA.md#debug-macros) and answer their MsgBox and InputBox prompts. Macros never run when a workbook opens; Workbook_Open and the other [events](docs/VBA.md#events) run only once you enable content. Macros cannot reach files, processes, the network or native libraries unless you allow it in the Trust Center. Sheets does not follow links to other workbooks.

### Work with your data

Use the File tab on Windows or the File menu on macOS. On Windows use Alt+F, then O for Open, A for Save As or P for Print. Use **Inspect VBA Project** under Open on Windows or in File on Mac to read macro source. On narrow windows, **More** reveals commands that do not fit.

Press F5 or Ctrl+G (Command+G on Mac), then choose **Special** to select cells with data validation or conditional formats. Choose All or Same to match the active cell.

Press **Shift+F10** for commands specific to the selected cells, rows or columns. **Alt+Down** on Windows or **Option+Down** on Mac opens the active validation list or filter. Use the arrows to navigate, Space to toggle a filter item, Enter to accept and Esc to dismiss. Use **Ctrl+T** for tables and **Ctrl+F3** for names on Windows. Use Command in place of Ctrl on Mac.

Press **F10** to display ribbon key tips. Use the displayed letter, Tab or arrow keys and Enter. Escape goes back. Windows also supports Alt+F/H/N/P/M/A/R/W/L to reach File, Home, Insert, Page Layout, Formulas, Data, Review, View or Developer. Pressing Alt alone does not open key tips. On macOS, use the system menus for workbook commands, including Edit, View, Insert, Format, Formulas, Data and Review.

Use **Formulas → Show Formulas** to switch between expressions and results. **F9** recalculates the workbook and **Shift+F9** the active sheet. **Formulas → Calculation Options** switches to Manual, which the XLSX keeps. **Ctrl+1** on Windows or **Command+1** on Mac opens Number Format. **View → Gridlines** toggles the grid.

| Tab | Try it |
|---|---|
| Home → Number Format | Select cells and choose Number, Currency, Percent or Date. Choose **Accounting**, **Comma**, **Long Date**, **Scientific** or **Fraction**. Increase or decrease decimal places across a selection. Accounting uses US dollar formatting with approximate spacing. Apply a custom mask like `000000`, `#,##0.00`, `0.0%` or `dd/mm/yyyy`. Formulas still use the numeric value. |
| Data | Sort ↑ and ↓ use the active column, excluding headers only if you leave them out of the selection. **Sort…** takes up to eight keys and offers header and case options. Select entire records or click inside a table. Filter by value matches the selected cell’s displayed value. Add filters on other columns to narrow the results. **Clear Column** removes one filter, **Reapply** updates matches after edits and **Show all** clears the sheet’s filters. Choose **Filter** or press Ctrl+Shift+L or Command+Shift+L to toggle a range filter. Click a header arrow to select values. Worksheet and table value filters save to XLSX, including blank values. PivotTable filters last for the session. |
| Home → Cells → Fill | Fill Down, Right, Up or Left copies the source edge with adjusted formula references. Series Down and Series Right extend two numbers. Choose Series to set a step and stop for linear, growth or date values. Drag the fill handle up, down, left or right. Double-click to extend down beside contiguous data. Auto Fill options switch between copying, series, formatting only and filling without formatting. Date options include weekdays, days, months and years. Pattern detection supports English lists, common date masks, US and ISO dates and padded numbers. |
| Insert → Table or Formulas → Name Manager | Select a rectangle, enter a name and choose **Set table** or **Define Name**. In Name Manager switch between Workbook and This Sheet. Select a name from the list to edit **Refers To**, jump to a range or delete the name. Undo and Redo restore definitions. A local name takes precedence on its own sheet. Use a qualified name like `=Orders!Price` from elsewhere. |
| Home → Alignment | Choose **Borders** for outside, inside, individual edges, double bottom or thick outline. The grid approximates some imported line styles and colors. **Merge & Center** or **Merge Cells** keeps the upper-left value. **Merge Across** joins each row separately and keeps its first value, up to 10,000 rows. Sheets rejects a merge that would discard other values. **Unmerge Cells** separates all merged ranges touching the selection. Each operation supports Undo. |
| View | Select B2 and choose **Freeze panes** to keep row 1 and column A visible. A2 freezes just row 1. B1 freezes just column A. Choose **Unfreeze** to reset. |
| Home → Conditional Formatting | Choose **Color scale**, **Data bars** or **Icons**, enter a numeric threshold for `>`, `<` or `=`, or enter a formula like `=$B2>15` and click **Formula**. **Clear rules** removes whole supported rules intersecting the selection. |
| Data → Data Validation | Use **Allow** to choose a list, whole number, decimal, date, time, text length or custom formula. Enter the criteria and choose **Apply**. A list can contain `Open,Closed` or refer to a range. Use **Input Message** for selection prompts and **Error Alert** for the alert style, title and message. Select the same range to edit or clear the rule. |
| Review → Protect Sheet | First turn off **Lock Cell** for the inputs you want people to edit. Select formulas and turn on **Hide Formula** to hide their expressions while protected. New sheet locks use no password. Imported workbook structure locks block creating tabs and reports. |
| Home → Cells | Resize the active column or row, or delete it. XLSX saves the dimensions. |
| Insert | Select consecutive rows or columns to insert or delete them together. Structural edits adjust supported cross-sheet references, names and table ranges. Disjoint selections and edits generating over 200,000 styles or formulas are blocked. |
| Insert → Link | Use Ctrl+K or Command+K to add, edit or remove a link and its ScreenTip. Enter a destination like `#Sheet1!A1` or an HTTPS URL. Choose **Open Link** to follow it. Single-cell links and literal HYPERLINK destinations appear underlined in blue. Row and column edits move the linked cell and keep the destination text unchanged. |
| Review → New Note | Press Shift+F2 to add or edit a legacy cell note. Enter inserts a line break, Ctrl+Enter or Command+Enter saves and Esc cancels. Look for a red corner or use Next Note and Previous Note across visible sheets. Show and Hide are local. Editing the body replaces rich text with plain text. Threaded discussions are read-only. |

Protection keeps ordinary sheet edits within unlocked cells. Password changes and fine-grained permissions such as allowing sorting on a protected sheet are unsupported.

Use **Duplicate Values**, **Unique Values** or **Top/Bottom Rules** in Conditional Formatting to highlight repeated values, ranks, percentages or values above and below average. These rules skip blanks.

In **Home → Conditional Formatting**, choose **Colors** to use a preset or enter a custom `#RRGGBB` value. For an existing rule, open **Manage Rules**, choose the rule, pick colors and use **Apply Colors**. Move rules up or down to change priority. **Stop If True** skips later rules when a comparison or formula matches. Theme and indexed colors may display differently from Excel.

For **Custom Filter**, click a worksheet or table header arrow. Enter a comparison such as `>=10` or a wildcard such as `East*`. Add an optional second test and choose And or Or. Click Compare to switch to Top or Bottom by count or percentage. Ranking includes ties. Select Reapply after changing data.

For **Text to Columns**, select one column of text. Open Data → Text to Columns, choose a delimiter or fixed widths and check the preview. You can change the destination. Review occupied cells before confirming replacement. Formula inputs and outputs are rejected.

For **Remove Duplicates**, select the records and choose Data → Remove Duplicates. Set the header option and select which columns define a match. The first matching record stays. Use Undo to restore the removed records. Use ordinary ranges or complete tables without active filters or hidden rows.

For **Flash Fill**, type an example beside a column of names, identifiers or other text. Select the result column and press Ctrl+E or Command+E. This local pattern matcher handles common initials, names, separators, email addresses and digit groups. It fills blank cells only, checks later examples and supports up to 20,000 rows. Review the values and use Undo to reverse the fill.

Row and column edits update supported table ranges, calculated columns, totals and structured references. Simple table value filters follow supported edits. Legacy notes, worksheet filter ranges, supported value, comparison and rank filters, scenarios and What-If data tables follow row and column edits. Sheets blocks edits that split a What-If table or delete required inputs. Header deletion and removing the last body row or column are blocked.

For an **Excel table**, include one row of unique text headers and at least one data row. Type or paste values immediately below the table to extend it, or add a header immediately to its right to include another column. Editing a header updates structured references, including column ranges and escaped names. Combine selectors such as `Orders[[#Headers],[#Data],[Sales]]` or use `[@Sales]` for the current row. Sheets writes the full `#This Row` selector to XLSX. Horizontal fill shifts relative column references. Copy and paste keeps the field names. Use **Calculated column** on a formula to fill an otherwise empty column. **Totals row** adds filtered sums, **Table style** switches between two styles, and **Filter ▾ → Select Multiple** lets you combine displayed values and blanks in a column. Choose **Apply** to filter or **Close** to discard pending choices. Selected values save to XLSX. Complex imported filters are preserved and changes to them are session-only. Tables with totals rows or hidden headers cannot be resized here.

For a **workbook name**, select the data cells, for example B2:B4, and name them `Revenue`. Entering a value in B5 extends the range used by `=SUM(Revenue)`. This expansion happens in Sheets for static workbook ranges. Formula entries alone do not trigger expansion. Excel receives the resulting absolute reference.

For a **PivotTable**, select up to 13 columns with unique headers. Arrange row fields first, then column fields, then numeric values. In **Insert → PivotTable** choose the number of **Rows** fields, then **Columns**, then Sum, Count, Average, Min or Max. For example, with Region, Rep, Product and Sales, choose two row fields and one column field to compare sales by product for each rep. Nested reports repeat labels, omit subtotals and support up to 200,000 output cells. **Refresh** updates the report after source edits and checks for occupied cells before expanding. Use **Add slicer** on a new single-category pivot to create a native Excel slicer. **Slice by value** changes the report totals and GETPIVOTDATA results. Single and multiple selections persist in Excel for supported single-category reports with one linked slicer. Refresh the cache in Excel first if the set of imported categories changes.

PivotTables made in Excel keep their saved cells. `GETPIVOTDATA` reads them from their cache, and **Refresh** recomputes them from the source range with the report's fields, filters, groups, summaries, **Show Values As** settings and layout. Saving writes the new cache and asks Excel to refresh on open. Calculated fields, OLAP and Data Model reports stay read-only. Click a cell in the report to open the **PivotTable Fields** pane beside the grid. Check a field to add it (numbers go to Values, other fields to Rows) or clear it to remove it. Drag a field between Filters, Columns, Rows and Values, or click it for Move Up, Move Down, Move to…, Remove Field and Value Field Settings. Value Field Settings sets the custom name, the summary function, Show Values As with its base field and item, and a built-in number format. The buttons under the areas switch between compact, outline and tabular layouts. Each change is one Undo step. The pane shows up to three fields per area. **Field List** on Insert → PivotTable or × on the pane hides it. PivotTables Sheets made itself appear in the pane read-only, because their fields follow the source columns. This has not yet been checked against desktop Excel; see [workbook fidelity](docs/FIDELITY.md).

For date grouping, put a date-formatted column first, followed by numeric measures. In Insert → PivotTable → Dates choose years, quarters, months or a combination before creating the report.

Choose **Insert → Charts → Radar** to compare series across categories. **Chart Design → Format Series** edits supported solid series colors. Chart Elements can show a data table below the chart, with optional legend keys.

For a bubble chart, select three numeric columns with labels for X, Y and size. Choose **Insert → Charts → Bubble**. The preview uses positive sizes and shows up to 12 points. Imported bubble series require equal-length ranges. **Chart Design → Change Chart Type** converts supported 2D column, bar, line and area plots. Complex series overrides can prevent conversion. For imported 3D bar, column, line, area, pie and radar charts you can change sources while preserving chart type and series count. The preview is two-dimensional.

For an imported chart, choose **Chart Design → Change Data Range**. Enter a rectangle such as `Sales!A1:D5` or choose **Use Selection**, choose rows or columns and apply. The top and left edges provide names and categories. Under Select Data enter a literal series name or a reference like `=Sales!B1`. Changing the number of series requires a supported layout.

For a **chart**, select labels and up to 12 numeric series, then choose **Insert → Charts**. Bar, column, line, area and scatter support multiple series. Pie and doughnut take one series. Scatter needs numeric X values. Combo needs two numeric series after the labels. Change a new single-series chart's type on its chart tab. Charts and pivots use fixed ranges of up to 10,000 data rows. The preview shows up to 12 points for the first four series. Use Insert → Charts → Chart Design to edit the title and legend on new or imported worksheet charts. Choose Next Chart to move between charts on the sheet. Add Chart Element lets you set axis titles and major gridlines on supported axis pairs and toggle value labels on single chart groups. The in-app preview summarizes axis names and leaves label placement to Excel. Linked axis titles and mixed or individual point labels are preserved. Edit linked titles in their source cells. For a single 2D bar or column group, choose Column, Bar, Clustered, Stacked or 100% Stacked. Mixed and 3D charts keep their original layout. For imported charts with worksheet references, use Select Data to change the labels and values of an existing series. Enter two equal-length rows or columns, up to 10,000 points each. The preview shows the selected series. For a single supported bar, column, area, line or scatter group, enter a name and two ranges and choose Add. Move Up, Move Down and Remove change the selected series. Linked names stay tied to their source cells.

For **Scenario Manager** under Data → What-If Analysis, select up to 32 numeric input cells. Enter a name and choose Add. Show restores the inputs, and Update records changed values. Undo reverses adding, editing, deleting or showing a scenario. **Data Table** calculates one- and two-variable tables. Select the full rectangle including headings and formulas and enter the row and/or column input addresses. Use same-sheet numeric input cells with up to 4,096 results per table. Nested data tables and inputs dependent on dynamic spill children are unsupported.

For **Goal Seek**, select a formula cell, open **Data → What-If Analysis**, enter the address of one numeric input, set lower and upper bounds and enter a target. A failed search leaves the inputs untouched. **Minimize** and **Maximize** accept up to eight comma-separated input cells with shared bounds. Choose **Constraints** for bounded linear optimization. Enter up to 32 linear comparisons after expanding ranges, for example `D1:E1<=F1:G1, A1:B1>=0`. For integer or binary inputs add rules such as `A1=integer, B1=binary`. The search stops at 1,024 branch nodes without applying a partial solution. The solver checks sample points for linearity and validates the final result. For continuous nonlinear rules switch Linear to Nonlinear in Constraints. The 96-iteration local search can miss a global optimum. Unconstrained optimization is also local.

Use a space to intersect ranges, as in `=SUM(A1:B4 B2:C5)`. Parenthesized unions can include multiple areas, as in `=INDEX((A1:B4,D1:E4),2,1,2)`.

Use `=@C1:C5` for the cell in column C on the formula’s row. Some Excel files store implicit intersection without an explicit operator. Sheets recognizes direct multi-cell ranges, SEQUENCE and selected INDEX formulas in legacy cells. Ambiguous legacy expressions can still differ.

The [function inventory](tests/functions.md) covers all 533 entries, including aliases and dot methods. The Windows Excel comparisons exercise 512 entries. Of those, 484 have a standalone call with a shared non-error expected result. The other comparisons include nested calls and error scenarios. Coverage includes partial implementations. See [external data and registered math](docs/EXTERNAL_DATA.md) for the HTTPS cache, image support, live TSV feeds and restricted calls. [Offline language tools](docs/OFFLINE_LANGUAGE.md) use language profiles and a workbook translation table.

**Forecasting is approximate.** `FORECAST.ETS` and its confidence, seasonality and statistics helpers use additive smoothing. See the [forecast comparison](tests/README.md#forecast-comparison) before relying on the results.

[ENTITY, FIELDVALUE and the nine dot methods](docs/ENTITIES.md) operate on typed values. The icon choices use approximate symbols. [CUBE formulas](docs/LOCAL_CUBES.md) query local workbook tables. Excel needs its own model connection to refresh them.

`STOCKHISTORY` reads a workbook table named `StockPrices` with Symbol, Date, Close, Open, High, Low and Volume columns. Supply one row per symbol and trading date. For example, `=STOCKHISTORY("DEMO",DATE(2024,1,2),DATE(2024,1,8),1,1,0,2,3,4,1,5)` groups the data by week. Daily and monthly intervals are also supported. This uses [Microsoft's property order](https://support.microsoft.com/en-us/excel/functions/stockhistory-function) and requires local data. It does not retrieve prices from Microsoft.

`LAMBDA` supports immediate invocation, local functions in `LET`, omitted arguments, `MAP`, `BYROW`, `BYCOL`, `SCAN`, `REDUCE` and `MAKEARRAY`. Functions can be passed as arguments or returned from other functions. Up to 4,096 temporary function slots are available per expression. Named recursive functions support up to 256 calls along a chain of direct calls, scalar IF branches and simple arithmetic. Other nested expressions can hit depth or calculation limits earlier. `NOW` and random functions use a calculation snapshot. `INFO` reports the Sheets version and a subset of workbook properties.

Set `SHEETS_LANGUAGE=ja-JP` for Japanese width conversion with `ASC`, `DBCS` and `JIS`. `FORMATNUMBER` keeps numeric values and supplies a preferred display format when cells use General. Explicit cell formats take precedence.

`GETPIVOTDATA` reads grand totals and visible intersections from Sheets PivotTables. For a nested axis, include all fields on that axis or omit them all for its total. `LOOKUP` handles sorted vectors and arrays. `EUROCONVERT` uses historical fixed rates and has separate native tests.

The formula engine handles grouped and pivoted dynamic arrays, reference metadata, and discrete distributions. `CELL` supports address, row, column, contents, type, format, color, parentheses, prefix, protect, width and filename. Width uses the default font and grid limits. Some custom formats and alignments are approximate. Filename is empty until the workbook has a path. Literal `HYPERLINK` addresses can be followed using Open Link. `FILTERXML` accepts a subset of XPath on local strings and rejects DTDs.

## Excel compatibility roadmap

In implementation order. Each box covers the full item.

- [x] Preserve workbook features on save, including formatting, relationships and embedded content, for supported XLSX edits.
- [x] Verify 3D references with six aggregate functions across four worksheets in desktop Excel.
- [ ] Support advanced references and formula-aware copy/paste, including mixed, cross-sheet, named and structured references.
- [x] Round-trip SEQUENCE, SORT, TAKE, DROP, CHOOSECOLS, CHOOSEROWS and TRANSPOSE spills and spill totals with desktop Excel.
- [ ] Expand formula coverage, spill dynamic arrays and recalculate only affected formulas.
- [x] Create, resize and expand single-header Excel tables and static workbook ranges.
- [x] Add numeric conditional rules, thin borders, horizontal alignment, merged cells and freeze panes.
- [x] Verify an exported workbook in desktop Excel before and after saving and reopening, including 14 modern formula results and scoped LET variables.
- [x] Add reference picking, a color-coded formula preview, completion suggestions, common argument hints and F4.
- [x] Add pointer selection, fill handle, vertical trackpad scrolling, multi-range formatting and context actions.
- [x] Compare over 7,000 formula results with Excel and publish a function inventory.
- [x] Add calculated columns, totals, table styles and value filters.
- [x] Add color scales, data bars, arrow icons and formula rules.
- [x] Add multiple value fields, category grouping, aggregation choices and native category slicers.
- [x] Export line, pie, scatter and combo charts and change new single-series chart types.
- [x] Exercise exported workbooks in Excel and check preservation against public sample workbooks.
- [x] Add list validation, dropdowns, bounded Goal Seek, local optimization and basic sheet protection.
- [x] Highlight the current formula argument, select and resize headers, and summarize selected values.
- [x] Add Find, Replace, Go To, AutoSum, directional fill and numeric series.
- [x] Sort records with multiple keys, ordered ties and one Undo.
- [x] Save whole-row and whole-column style defaults and cell-level exceptions.
- [x] Add and reorder series in supported 2D worksheet charts.
- [x] Extend array-valued LAMBDA helpers, spill handling and scalar versus array type checks.
- [x] Format cells in a six-tab editor with a preview and grouped Undo.
- [x] Adjust merges and inherit neighboring styles during row and column edits.
- [x] Add chart axis titles, value gridlines and group value labels.
- [x] Pass functions as arguments, return closures and retain lexical bindings.
- [x] Add bounded recursive named LAMBDA calls, reference intersections and unions.
- [x] Filter by numeric comparisons, wildcard text, rank and percentage.
- [x] Retarget supported validation rules, conditional formats, print settings and frozen panes on row and column changes.
- [x] Open filters on column headers and save worksheet value filters with selected rows.
- [x] Remove duplicate table records and preserve totals.
- [x] Evaluate explicit implicit intersection with `@` and read supported legacy formulas.
- [x] Split delimited or fixed-width text and remove duplicate records from selected ranges.
- [x] Edit legacy notes and single-cell links.
- [x] Move worksheet filters with bulk row and column edits.
- [x] Insert and delete rows and columns within supported tables, including calculated columns and totals.
- [x] Preserve and highlight trim references, including `A1.:D20`, `A1:.D20` and `A1.:.D20`.
- [x] Add Flash Fill for common examples and Series controls for step and stop values.
- [x] Adjust qualified references, workbook names and local names during supported row and column edits.
- [x] Add Paste Special, aligned multi-area copy, tiled paste and grouped Undo.
- [x] Paste linked cells, column widths, transposed references, number formats and arithmetic operations.
- [x] Move worksheets from Home → Cells → Move Sheet. Keep linked ranges, scoped names and tab identities. Move the tab back manually to reverse the change.
- [x] Create multi-series charts and save column, area and doughnut charts.
- [x] Evaluate full-axis expressions in supported lookups, FILTER and numeric aggregates using sparse ranges.
- [x] Expand shared formulas, detach edited groups and remove stale calculation chains.
- [x] Extend selections with the fill handle in four directions and change Auto Fill options.
- [x] Add Save a Copy and TSV export to both desktop File menus.
- [x] Insert references at the formula caret and replace selected text while keeping the rest of the formula.
- [x] Underline references inside the formula bar in their grid colors.
- [x] Copy sparse areas, paste matrices into matching selections and move disjoint cells on the same sheet.
- [x] Move cells across sheets with grouped undo and update direct A1 references, complete ranges and static workbook names.
- [x] Create nested PivotTables with multiple row, column and value fields. Verify refresh and GETPIVOTDATA after Excel saves and reopens them.
- [x] Hide and unhide worksheets and keep the active sheet visible.
- [x] Wrap cell text and set vertical alignment.
- [x] Rename sheets and verify references and reports after an Excel round trip.
- [x] Apply individual borders, scientific, accounting and fraction formats and adjust decimal places.
- [x] Synchronize category selections and PivotTable totals with one linked slicer.
- [x] Add font sizes, emphasis, font and fill colors and native desktop font selection.
- [x] Group PivotTables by year, quarter and month, including nested combinations.
- [x] Query and refresh PivotTables created in Excel from their cache and source, including value summaries, Show Values As, groups, filters and layouts. Not yet verified in desktop Excel.
- [x] Rearrange the fields of PivotTables made in Excel from a PivotTable Fields pane. Not yet verified in desktop Excel.
- [x] Edit chart titles and legends and preserve existing series through an Excel round trip.
- [x] Copy formatting with Format Painter and edit multiline cell values in place.
- [x] Switch imported two-dimensional bar and column charts between clustered and stacked layouts.
- [x] Save worksheet print areas, repeated titles and page settings through an Excel round trip.
- [x] Use saved external workbook values without opening link targets.
- [x] Change category and value ranges on supported imported series and refresh the chart caches.
- [x] Add Find All, search order, wildcard matching and grouped workbook replacements.
- [x] Extend 3D references with 199 Excel-verified combinations.
- [x] Manage worksheet-scoped names with shadowing, deletion and Undo.
- [x] Select validation and conditional formatting with Go To Special.
- [x] Select by cell type, row or column differences and same-sheet dependencies.
- [x] Navigate or define ranges with the editable Name Box.
- [x] Show value, series, category and percentage labels on supported charts. Fit logarithmic, polynomial, power, exponential and moving average trendlines.
- [x] Add linear trendlines with equations and R², chart data tables and editable value-axis bounds on supported charts. Scatter charts also support X bounds. Logarithmic and reversed scales remain read-only.
- [x] Create radar charts, format supported series colors and show chart data tables.
- [x] Add bubble charts, switch standard 2D chart types and edit imported 3D and radar source ranges.
- [x] Circle invalid data and move supported validation and conditional formats with Cut.
- [x] Edit supported chart data ranges, linked series names and row or column orientation.
- [ ] Edit arbitrary imported chart types, series and layouts.
- [x] Navigate selected ranges, cancel pending edits and fill a selection with Ctrl+Enter or Command+Enter.
- [x] Apply seven types of data validation and check them in desktop Excel.
- [x] Index scalar dependencies across worksheets and compare incremental results with a full recalculation.
- [x] Set RGB fills, bars and two-color scales, reorder conditional rules and apply Stop If True.
- [x] Protect individual cells, hide protected formulas and respect workbook structure locks.
- [x] Skip hidden and filtered cells during keyboard navigation and selection.
- [x] Add duplicate, unique, top, bottom and average conditional formats.
- [x] Draw imported between, text, date, blank and error rules, three-color scales, data bars with negative values and all icon sets, keeping their XML. Not yet verified in desktop Excel.
- [x] Add bounded linear Solver constraints with independent HiGHS reference models.
- [x] Solve bounded integer and binary linear models.
- [x] Manage scenarios and recalculate one- and two-variable data tables in Excel workbooks.
- [x] Preview print selections and visible worksheets with page settings.
- [x] Add a bounded local search for continuous nonlinear constraints.
- [x] Evaluate named formulas and named LAMBDA functions, including dynamic OFFSET and INDEX ranges.
- [x] Add ribbon key tips, customizable Quick Access pins and native Mac workbook menus.
- [x] [Compare the ribbon and keyboard shortcuts with Excel](docs/RIBBON.md) on Windows and Mac. Add Insert and Delete Cells, Repeat (F4), row and column selection and two-letter key tips.
- [ ] Match every Excel ribbon command and keyboard shortcut. [docs/RIBBON.md](docs/RIBBON.md) lists what is missing.
- [x] Copy validation settings and move notes and What-If inputs on row and column edits.
- [x] Add pinned recent workbooks, Quick Access commands and a prompt before replacing unsaved work.
- [x] [Inspect and parse VBA source](docs/VBA.md) from the Developer tab or the command line.
- [x] [Edit VBA code](docs/VBA.md#edit-code), insert, rename and remove modules, and save the project into .xlsm workbooks.
- [x] [Run VBA macros](docs/VBA.md#run-macros) from the Macros dialog and the Immediate Window in a sandbox with Trust Center settings.
- [x] [Debug VBA macros](docs/VBA.md#debug-macros) with breakpoints, stepping, locals, watches and the call stack, and answer MsgBox and InputBox while a macro runs.
- [x] Run [workbook and worksheet events](docs/VBA.md#events) (Workbook_Open, Worksheet_Change, Worksheet_SelectionChange, Workbook_BeforeSave) after content is enabled.
- [x] [Record macros](docs/VBA.md#record-macros) from the Developer or View tab, with absolute or relative references, into VBA that the interpreter replays. Sorting, fills, copy and paste and some formats are not recorded yet.
- [x] Show [UserForms](docs/VBA.md#userforms) from macros with their designer controls and events, and keep form designers byte for byte on save.
- [x] Match desktop Excel on the VBA language and library: 3,656 of 3,659 language cases and 1,714 of 1,717 library expressions recorded from desktop Excel match. [Known gaps](tests/vba_run/known-gaps.txt).
- [x] Match the Excel object model in macros. Range, Cells, Worksheets, Application, Selection, formulas, formatting and sheet operations match desktop Excel on all 117 recorded [object-model cases](tests/vba_excel/expected.tsv) (3 more stall in Excel and are unrecorded), and 13 of the 15 [business macros](tests/vba_real/README.md) produce Excel's results. The other two need a person (a UserForm) or are blocked by the sandbox by design.
- [ ] Support Power Query. Sheets keeps query parts intact, shows queries in **Data → Queries & Connections**, and refreshes a subset of M in a sandbox. See [Get & Transform](docs/EXTERNAL_DATA.md#get--transform-power-query) for what works. Not yet verified against desktop Excel.
- [x] Open and save Excel Binary Workbooks (.xlsb). Values, formulas, names, styles, sizes, merges and VBA projects round-trip; Excel 16 opens the Sheets-written file without repair, matches its values and formulas, and Sheets reads back the copy Excel saves (`verify-workbook.sh --xlsb`, 2027-01-01). See [.xlsb support](#xlsb-support).
- [x] Open and save Excel 97-2003 workbooks (.xls, BIFF8). Sheets reads and writes values, shared strings, formulas with their cached results (cell, area, 3D and name references, operators, arrays, the BIFF function table, newer functions as hidden function names and Analysis ToolPak functions as add-in names, as Excel writes them), legacy array formulas, number formats, fonts, fills, borders, alignment, column widths, row heights, hidden rows and columns, merges, defined names, hidden sheets and the 1904 date system. A VBA project is kept byte for byte and never runs on open. Password-protected and Excel 5.0/95 files are refused with a message. Charts, pictures, notes, conditional formats, validation, protection, pivot tables, chart sheets and Excel 4.0 macro sheets are not read or written; cells past row 65,536 or column IV are dropped on save. Checked with hand-built BIFF fixtures and an Excel-written file; Excel 16 opens the Sheets-written .xls without repair, matches every value, formula, format, merge and name, and Sheets reads back the copy Excel saves (`verify-workbook.sh --xls`, 2027-01-01).

### Working so far

- Formula support includes `COUNTIF`, `COUNTA`, `SUMSQ`, `TEXT`, `LEFT`, `RIGHT`, `MID`, `LEN`, `CONCAT`, `CONCATENATE`, `LOWER`, `UPPER`, `DATE`, `TODAY`, `IFNA`, `IFS` and `SWITCH`. New workbooks use the 1900 date system. Imported 1904 workbooks retain their calendar for dates, display, business days and linked sheets. Date series, pivot groups and monthly forecast calculations use the workbook calendar. Coupon and accrued-interest functions match desktop Excel at month ends, around the fictitious 1900-02-29 and at year 9999 in 1904 workbooks. Use `YEAR`, `MONTH`, `DAY` and `WEEKDAY` on date serials, `EDATE` to shift by months and `EOMONTH` for the last day of a month.
- Use `TIME(hour, minute, second)` to build a time and `HOUR`, `MINUTE` or `SECOND` to read numeric date/time serials. **Home → Number Format → Time** displays hours, minutes and seconds. Custom formats include `hh:mm` and `h:mm:ss AM/PM`. Use `TIMEVALUE("1:05 PM")` to convert English clock text to a fraction of a day. The time functions accept hours and minutes with optional whole seconds, AM or PM and an optional ISO date prefix. Other locales and fractional seconds in text are unsupported.
- `VLOOKUP`, `HLOOKUP`, `MATCH`, `XLOOKUP` and `XMATCH` support exact, approximate and wildcard searches. `XLOOKUP` can return a whole row or column and both modern functions accept arrays of search keys, regular expressions and reverse searches. For example, `=XLOOKUP("West",A:A,B:D)` spills three values. Use sorted inputs for classic approximate lookups. `INDIRECT` supports A1 references and R1C1 addresses such as `=INDIRECT("R[-1]C",FALSE)`. `OFFSET` accepts negative heights and widths. Range endpoints can use INDEX, XLOOKUP, INDIRECT and OFFSET, as in `=SUM(A1:INDEX(A1:A10,5))`.
- XLSX import follows worksheet relationships, including reordered sheets. New tabs get their own worksheet files and relationships.
- <a id="xlsb-support"></a>**.xlsb** (Excel Binary Workbook) opens from File → Open and saves from Save As. Sheets reads worksheets, numbers, text, rich text (as plain text), booleans, errors, shared strings, formulas with their cached results (including shared and array formulas), defined names, column widths, row heights, hidden rows and sheets, tab colors, merges, number formats, fonts, fills, borders, alignment and the 1904 date system. It writes the same back with Excel's formula tokens, function numbers and names, and keeps a workbook's VBA project byte for byte. Macros never run on open. Charts, comments, tables and structured references, PivotTables, conditional formats, data validation, hyperlinks, links to other workbooks, what-if data tables, chart sheets and Excel 4.0 macro sheets are not read from .xlsb, and a save that needs them stops with a message and leaves no file; save as .xlsx or .xlsm instead. Dynamic-array formulas save as legacy array formulas, the calculation mode is not saved and VBA signatures are dropped. A formula Sheets cannot decode keeps its saved value, and the open reports how many.
- **OpenDocument (.ods)** files open and save from File → Open and Save As. Sheets reads and writes sheets, values, OpenFormula formulas (translated to and from Excel syntax, with cached results), merged cells, column widths, row heights, hidden rows and columns, hidden sheets, workbook and sheet names, bold, italic, fill colours and number, currency, percentage, date and time formats. Repeated rows and cells expand up to 4 million cells. Array formulas come back as one anchor that spills again. Charts, images, comments, borders, fonts other than bold and italic, conditional formats, validation, filters, print settings and protection are not read, and a save writes a new package without them. Saves keep a numbered backup, as for XLSX. Function names outside Excel's and LibreOffice's shared set, format conditions other than the sign, and Excel tables, structured references and external links may not survive. Tests cover hand-written LibreOffice-style files. `./scripts/verify-ods.sh` checks a Sheets-written file against both: LibreOffice 26.8 converts it to .xlsx and back, and Excel 16 opens it, matches its 15 formula values, formulas, merges and formats, and saves it as .ods; Sheets reads every copy back (2 January 2027).
- Bold and fill edits keep the cell’s number format, border and alignment. Other cells sharing its original style stay unchanged. Merged ranges, validation rules and drawings survive these edits.
- Sheets refreshes cached results for supported scalar formulas on edited sheets. Other formulas may need recalculation in Excel.
- Reference another tab with `=SUM('Q1 Sales'!B2:B10)`. Changes to source cells update linked tabs and their saved formula results.
- Use imported workbook and worksheet names for static ranges, such as `=SUM(OrdersTotal)`. Excel tables support column and current-row references like `=SUM(Orders[Amount])` and `=[@Units]*[@Price]`. For a workbook formula, type the name in **Formulas → Name Manager**, choose **Refers To**, enter a formula such as `=SUM(Orders[Amount])` or `=LAMBDA(amount,amount*2)`, then Apply. Use absolute sheet-qualified cell references in named formulas. Relative name origins and arbitrary external links are unsupported.
- **External references** read values already cached in the workbook. Sheets does not open external links or download updates. These values may be stale. Refresh them in Excel before saving the source workbook. Links without suitable cached worksheets can return `#REF!`.
- **3D references** such as `=SUM(Jan:Mar!B2:B10)` include both endpoints and every worksheet between them. Use SUM, AVERAGE, COUNT, COUNTA, MIN or MAX with a cell, rectangle or whole row or column. Other supported combinations include 3D statistical operations, TEXTJOIN, VSTACK, HSTACK, TOCOL and TOROW. Quote names with spaces together, as in `=MAX('Jan Sales:Mar Sales'!B2)`.
- **Large totals** such as `=SUM(A:Z)` and `=COUNT(Jan:Mar!A:Z)` skip unused cells in sparse ranges. The six aggregate functions above still track the whole range for edits. Dense ranges and array expressions remain subject to calculation limits.
- Split text with TEXTBEFORE, TEXTAFTER and TEXTSPLIT. Uneven TEXTSPLIT rows and stacked arrays put `#N/A` in missing cells. You can provide a pad value to TEXTSPLIT or replace individual errors with IFNA and IFERROR. Engineering functions cover base conversions, bitwise operations and complex arithmetic with i or j.
- Array tools include HSTACK, VSTACK, EXPAND, TOCOL, TOROW, WRAPROWS, WRAPCOLS, TRIMRANGE and SORTBY. For multi-key SORTBY, specify the sort order for every key. Use MMULT, MINVERSE, MDETERM and MUNIT for matrix calculations.
- Statistics include AVERAGEIF, rank, percentile, quartile, covariance and simple linear regression. Financial functions include PMT, PV, FV, IPMT, PPMT, NPV, IRR and RATE. Iterative rates can converge differently on unusual cash flows.
- Use `TEXT` with numeric masks for grouping, percentages, conditional sections, currency, engineering notation and fractions. Sheets uses US separators. Spacing is approximate and mask colors may be ignored.
- Use `TEXT` with date, clock and elapsed masks such as `yyyy-mm-dd`, `h:mm AM/PM` and `[h]:mm:ss.000`. Date names use English and the workbook calendar.
- Use FIND for case-sensitive text searches and SEARCH for wildcards. CHAR and CODE use Windows-1252. DOLLAR uses US currency conventions. Mathematical functions include combinatorics, trigonometry and rounding to multiples.
- Use `STDEV.S` and `VAR.S` for samples, or `STDEV.P` and `VAR.P` for populations. Legacy names `STDEV`, `VAR`, `STDEVP` and `VARP` are also supported.
- **SUBTOTAL** accepts codes 1 through 11 and 101 through 111. Both groups skip rows filtered out in Sheets and ignore nested subtotals. The second group also skips manually hidden rows. On import, hidden rows excluded by a supported table filter count as filtered, even if also hidden manually. Other hidden rows count as manually hidden.
- Moving cells updates direct references, supported validation rules, same-sheet scenario and What-If inputs and rectangular ranges moved as a unit. On cross-sheet Cut, moving one complete edge of a range can shrink it to the remaining rectangle. Supported absolute references in named formulas and worksheet-scoped names follow the move. Supported conditional formats move with the cells, including Excel 2010 data bars and icon sets stored in the worksheet extension (not yet checked against desktop Excel). Structured, external, 3D and text-built references and charts may need manual updates. Some moves involving protected sheets or scoped names are blocked.
- IF, IFS, SWITCH, IFERROR, IFNA, binary operators and common math, statistics and text functions can spill multiple results. A single row or column broadcasts over the other dimension. Use `=IF({1;0},{1,2},{3,4})` to return two rows.
- Copying formulas within Sheets adjusts relative references and honors `$A1`, `A$1` and `$A$1`. Whole rows and columns work within calculation limits.
- Arrays spill into empty cells. Try `=SEQUENCE(3,2)` in A1 and `=SUM(A1#)` in D1. Select a result to highlight the array and see its source formula. Use the Go to button beside the formula to select its source cell. A blocked spill returns `#SPILL!`.
- Single-cell edits and value-only pastes recalculate dependent scalar formulas, including across sheets. Names, tables, volatile functions, spills, errors, complex edits and large range graphs can trigger a full recalculation.
- **Data → Data Validation → Circle Invalid Data** scans up to 200,000 cells, marking up to 255 invalid cells. Choose Next Invalid to visit them. Clear or rerun the scan after edits. Circles are temporary. Validation checks completed entries, pasted values and replacements. Stop alerts reject invalid entries. Direct entry and Ctrl+Enter prompt before accepting a warning or information alert. Bulk pastes and replacements display notices. Imported rules spanning disjoint areas remain in place. Date and time checks accept text without changing its storage type.

### Check against desktop Excel

Run the packaged executable with `--preview-formula` to check reference colors on an unsaved example. Run `./scripts/verify-excel.sh` for the 34,015 formula cases and `./scripts/verify-workbook.sh` for an XLSX round trip. The workbook check edits source data in Excel, refreshes the PivotTable, checks the chart, formulas, table, name and formatting, then repeats after reopening. Sheets reads the Excel-saved copy and tests further edits. See [Windows lab setup](tests/README.md).

## 🛠 Build it

On Apple Silicon, install Blood 0.0.26, Xcode Command Line Tools, `fd` and `ripgrep`.

```sh
./scripts/build.sh macos
open dist/Sheets.app
```

Run `./scripts/build.sh` for all three targets. Windows uses `uv` to install Zig 0.15.2. Linux needs Docker with amd64 support. Both x64 builds require x86-64-v3.

On Ubuntu 24.04, keep `libwgpu_native.so` beside `Sheets`. You’ll need Vulkan and the desktop libraries. Enter full file paths in the File tab.
