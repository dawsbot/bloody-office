# Ribbon, menus and shortcuts

This page compares Sheets with the Excel 365 ribbon. Each command is marked
**yes** (works like Excel), **partial** (works with limits) or **missing**.

The keyboard shortcuts for Windows and Mac are in
[`tests/shortcuts.tsv`](../tests/shortcuts.tsv). A test sends every listed
key to the grid and checks which command it runs. `--verify-ribbon` runs the
same check from each release binary, so the Windows rows are checked on
Windows.

Sheets shows one row of ribbon commands at a time. A group button such as
**Cells** or **Find** opens that group's commands, and **‹ Home** goes back.
On Windows, Alt (or F10) shows key tips. Home accepts Excel's two-letter tips:
Alt+H, F, D opens Find; Alt+H, A, C centers; Alt+H, V, S opens Paste Special;
Alt+H, I inserts cells; Alt+H, D deletes cells. On the Mac, the workbook
commands are also in the native Edit, View, Insert, Format, Formulas, Data and
Review menus.

## Summary

| Area | Yes | Partial | Missing |
|---|---:|---:|---:|
| Ribbon commands (below) | 95 | 73 | 0 |
| Windows shortcuts | 143 | 7 | 0 |
| Mac shortcuts | 98 | 9 | 0 |

New shortcuts: Alt+Q opens a Tell Me box that filters ribbon command names
(Enter runs the first match), Ctrl+Shift+F3 opens Create from Selection,
Ctrl+Shift+A fills in argument names after `=NAME(`, and Ctrl+6 hides or
shows objects. F1 (offline Help strip), Ctrl+Q (Quick Analysis strip that
opens the existing commands) and F6 (ribbon, formula bar, grid and sheet
tabs, but not task panes) are partial. On the Mac, Command+T toggles
absolute references while editing and Command+Shift+X is strikethrough;
Command+Shift+Z stays Redo, so "select visible cells" is partial.
Ctrl+Shift+Enter enters a legacy array formula over the selection: each cell
gets its element, a scalar fills every cell, one row or column repeats, and
cells past the result show #N/A. The formula bar shows `{=...}`, editing or
clearing part of an array is refused with "You can't change part of an
array.", and it saves as `<f t="array" ref="...">` with cached values.
Ctrl+Shift+PageDown (group sheets) is now complete: Ctrl+click and
Shift+click on tabs group them, the tab menu has Select All Sheets and
Ungroup Sheets, a grouped edit is one undo step that restores every sheet,
and groups reopen from `tabSelected`. Before these the Windows shortcut
counts were 141 / 8 / 1, and before that 141 / 7 / 2. Before that the shortcut counts were 137 / 4 / 9 on Windows and 96 / 8 / 3 on the Mac.

Home → Cell Styles now uses real named styles that cells inherit from, with
the full built-in gallery, New Cell Style, Modify, Duplicate and Delete, and
Home → Format as Table opens Excel's table style gallery with Table Style
Options and New Table Style. Both rows stay partial (see their notes), so
the counts did not change. Before it the ribbon counts were 95 / 73 / 0.

View → Zoom now allows 10% to 400% as Excel does, so Zoom to Selection
moved from partial to yes, and View → Window → Split gives four panes
that scroll on their own and is saved. Before it the ribbon counts were
94 / 74 / 0.

The cloud rows now work offline: File → Share, Publish, Account and
Feedback, Home → Analyze Data and Review → Translate. Each moved from
missing to partial. Before it the ribbon counts were 94 / 70 / 4.

Data → Data Tools gained Relationships and Manage Data Model, so that row
moved from missing to partial. Before it the ribbon counts were 94 / 69 / 5.

Data → Get & Transform gained From Web and From Picture. The row was
split into two partial rows. Before it the ribbon counts were 94 / 67 / 6.

Insert → Maps gained Filled Map, so the Maps row moved from missing to
partial. Before it the ribbon counts were 94 / 66 / 7.

Insert gained Icons, SmartArt and Screenshot. The Illustrations row was
split into three partial rows. Before it the ribbon counts were
94 / 63 / 8.

Developer → Controls gained Design Mode, Properties for ActiveX
controls, View Code and Run Dialog, and Insert gained the ten ActiveX
controls. That row moved from missing to partial. Before it the ribbon
counts were 94 / 62 / 9.

Developer gained the Add-ins group (Excel Add-ins, Add-ins and COM
Add-ins), and File → Save As gained Excel Add-in (.xlam). The Add-ins row
was split into two, so the totals differ. Before it the ribbon counts were
94 / 60 / 10.

Insert gained WordArt, Signature Line, Object and Equation. The Text row
was split into three, so the totals differ. Before it the ribbon counts
were 94 / 56 / 12.

View gained the Window group (New Window, Arrange All, Hide, Unhide, View
Side by Side, Synchronous Scrolling, Reset Window Position, Switch
Windows). Before it the ribbon counts were 94 / 55 / 13.

Review gained Spelling (F7) and Thesaurus (Shift+F7). F7 was a missing
shortcut row on each platform and Shift+F7 is a new row. Before it the
counts were 93 / 55 / 14 ribbon commands, 135 / 4 / 10 Windows shortcuts
and 94 / 8 / 4 Mac shortcuts.

Home → Cells → Insert Cells and Delete Cells now move a whole table,
add and remove table rows and columns, and refuse only shifts that
would split a table, as Excel does. Home → Editing → Clear All and Clear
Formats now take conditional formats off the cleared cells. Those three
rows are now yes. Before it the ribbon counts were 90 / 58 / 14.

Developer gained the XML group (Source, Map Properties, Import, Export,
Refresh Data). Before it the ribbon counts were 90 / 57 / 15.

Insert gained Comment, Home → Cells gained Insert Sheet Rows, Insert
Sheet Columns and Insert Sheet, Formulas gained Use in Formula and Review
gained Protect Workbook, so those four rows are now yes. Insert Cells went
back to partial: it refuses to shift cells of a table, where Excel moves a
whole table. Before it the ribbon counts were 87 / 60 / 15.

View gained the Sheet View group (Keep, Exit, New, Options). Before it
the ribbon counts were 87 / 59 / 16.

Data → Get & Transform gained Existing Connections and Recent Sources,
and Queries & Connections gained Properties. The Get & Transform row was
split, so the totals differ. Before it the ribbon counts were 87 / 57 / 17.

Review gained Check Accessibility and Allow Edit Ranges, and Data →
Queries & Connections gained Edit Links. The Queries & Connections row
was split (Properties is still missing), so the totals differ. Before it
the ribbon counts were 87 / 54 / 19.

Page Layout → Themes gained Themes and Effects, and Insert → Tables gained
Recommended PivotTables. The Themes row was split, so the totals differ.
Before the change the ribbon counts were 87 / 51 / 21.

Developer → Controls gained Insert (Form Controls) and Format Control
with Assign Macro. The Controls row was split, so the totals differ.
Before the change the ribbon counts were 87 / 49 / 21.

The Arrange commands (Bring Forward, Send Backward, Selection Pane, Align,
Group, Rotate) and Home → Find → Select Objects and Selection Pane moved
from missing to partial; Arrange and Select Objects were split into rows.

An earlier change added AutoFit, Insert Function and the Function Library,
Calculation Options with Calculate Sheet, Move or Copy Sheet and Tab Color,
page breaks with Page Break Preview and Scale to Fit, Subtotal, Advanced
Filter, indent and orientation, and the Cell Styles gallery. It also added
Ctrl+F1, F8, Shift+F8, End mode and the Mac font size shortcuts. Some rows
were split, so the totals differ. Before the change the counts were:

| Area | Yes | Partial | Missing |
|---|---:|---:|---:|
| Ribbon commands | 71 | 18 | 48 |
| Windows shortcuts | 123 | 4 | 21 |
| Mac shortcuts | 86 | 9 | 9 |

A later change added Sparklines and the F11, Alt+F1, Alt+PageDown,
Alt+PageUp and Ctrl+8 shortcuts. Before it the counts were 85 / 20 / 35
ribbon commands, 131 / 3 / 14 Windows shortcuts and 93 / 8 / 5 Mac
shortcuts.

A later change added Create from Selection, Zoom to Selection, Workbook
Statistics and Consolidate. Two rows were split, so the totals differ.
Before it the ribbon counts were 85 / 21 / 34.

A later change added the Review Comments commands and Split. The Window
row was split, so the totals differ. Before it the ribbon counts were
87 / 23 / 32.

A later change added Record Macro and Use Relative References. Before it
the ribbon counts were 87 / 25 / 31.

A later change added the workbook theme: Page Layout → Colors and Fonts,
and theme colours with tints in Fill Color and Font Color. The Themes row
was split, so the totals differ. Before it the ribbon counts were
87 / 27 / 29.
A later change added Pictures, Shapes and Text Box. The Illustrations and
Text rows were split, so the totals differ. Before it the ribbon counts
were 87 / 29 / 29.
A later change added Recommended Charts and listed the Excel 2016 chart
types (Waterfall, Histogram, Treemap, Sunburst, Funnel) apart from Maps,
which is still missing. The Charts row was split, so the totals differ.
Before it the ribbon counts were 87 / 31 / 29.
A later change added Arrange (Bring Forward, Send Backward, Align, Group,
Rotate), Select Objects and the Selection Pane. Before it the ribbon
counts were 87 / 33 / 28.

A later change added Header & Footer, Page Layout view, Custom Views and
Background. The Text and Workbook Views rows were split, so the totals
differ. Before it the ribbon counts were 87 / 40 / 26.

A later change added threaded comments: Review → New Threaded Comment,
Reply, Resolve or Reopen, Delete Thread and Convert to Comments, and moved
Insert → Comment (threaded) from missing to partial. Before it the ribbon
counts were 87 / 44 / 24.

A later change added Data → Forecast Sheet, Insert → Timeline and Insert →
Symbol. The Symbols row was split (Equation is still missing), so the totals
differ. Before it the ribbon counts were 87 / 46 / 23.

## File (Backstage)

| Command | Status | Notes |
|---|---|---|
| Home, New, Open, Info | yes | Windows and Linux Backstage; native File menu on the Mac |
| Save, Save As, Save a Copy | yes | |
| Print (with preview and page settings) | yes | |
| Export (PDF, CSV, TSV) | yes | New: Export as PDF and Save As → Save as PDF (on the Mac, File → Export as PDF…) for the active sheet, the entire workbook or the selection. Pages follow Print: print areas, manual and automatic page breaks (down, then over), Scale to Fit and scale percentages, orientation, paper, margins, print titles, gridlines, headings, the sheet name option and headers and footers with live page numbers. Blank pages are left out, as in Excel. Cells use the PDF standard 14 fonts (Arial as Helvetica, Times New Roman as Times, Courier New as Courier) with their metrics; pictures and IMAGE results are JPEG or Flate images; charts are drawn as vector paths from the grid's chart preview. See [FIDELITY.md](FIDELITY.md) for the limits |
| Share, Publish | partial | New. Sheets works offline: it does not upload to OneDrive or SharePoint and does not send email, and the Share page says so. **File → Share** (Z) has **Send as XLSX** and **Send as PDF**, which save a copy (with the workbook's name, .xlsm when it has macros; the PDF as Export prints it) in a new temporary folder and show it in Finder or Explorer, ready to attach to a message; the workbook, its path, unsaved changes and the recent list stay as they were. **Export as PDF…** is the Export page's command. **File → Publish** (U) explains that Power BI is an online service that needs a Microsoft account, so Sheets cannot publish to it. Co-authoring, links and permissions are missing |
| Close | yes | |
| Options | partial | Sheets preferences and Trust Center settings |
| Account, Feedback | partial | New. **File → Account** (D) shows the product information: name, version and build, platform, and the headings of the bundled licences, whose full texts ship as THIRD_PARTY_NOTICES.txt. There is no sign-in: Sheets has no accounts and sends nothing over the network. Sheets draws its window in one colour scheme, so there is no Office Theme choice. **File → Feedback** (K) takes a comment and either saves it, with the version and platform, as a text file in a Feedback folder beside Sheets' settings (shown in Finder or Explorer), or copies a prefilled GitHub new-issue link to the clipboard for you to open and submit. Sheets never sends feedback itself |

## Home

| Group | Command | Status | Notes |
|---|---|---|---|
| Clipboard | Paste | yes | |
| Clipboard | Paste Special (values, formulas, formats, transpose, operations, skip blanks, links, column widths) | yes | |
| Clipboard | Cut, Copy | yes | |
| Clipboard | Format Painter | yes | |
| Font | Font family and size | yes | |
| Font | Increase and decrease font size | yes | A+ and A- under **Font**; Command+Shift+> and < on the Mac |
| Font | Bold, Italic, Underline, Strikethrough | yes | |
| Font | Borders | yes | **Line Color** sets the pen for the next borders (Automatic, standard and theme colours with tints, or #RRGGBB), as in Excel; theme edges recolour with the theme. Line Style beyond the weights and Draw Borders are missing |
| Font | Fill Color, Font Color | yes | |
| Alignment | Top, Middle, Bottom | yes | |
| Alignment | Left, Center, Right | yes | |
| Alignment | Orientation | partial | All five angles save as textRotation; vertical, up and down text draw stacked. The ui package cannot rotate glyphs on the desktop, so angled text (1-89 and 91-179 degrees) draws each character upright along the slanted baseline, and the row grows to fit |
| Alignment | Increase and decrease indent | yes | Levels 0 to 15, saved as the alignment indent |
| Alignment | Wrap Text | yes | |
| Alignment | Merge & Center, Merge Across, Merge Cells, Unmerge | yes | |
| Number | Number format list | yes | |
| Number | Accounting, Percent, Comma | yes | |
| Number | Increase and decrease decimal | yes | |
| Number | More Number Formats (Format Cells) | yes | |
| Styles | Conditional Formatting | yes | Color scales, data bars, icons, top/bottom, duplicates, formulas, Manage Rules |
| Styles | Format as Table | partial | **Home → Format as Table** opens a gallery of Excel's 60 built-in table styles (Light 1-21, Medium 1-28, Dark 1-11) and the workbook's custom ones. Choosing one converts the selection (or the current region) to a table, with **My table has headers** (off puts Column1, Column2… in the empty row above), or restyles the table under the cursor. Table Style Options toggle Total Row, First Column, Last Column, Banded Rows and Banded Columns, saved in `tableStyleInfo`. Header rows, totals, bands and first/last columns draw with fills and text colours worked out from the theme accents per family. **New Table Style** makes a custom style with Whole Table, Header Row, First Row Stripe and Total Row fills, saved in styles.xml `tableStyles` with dxfs; custom styles from files draw from their dxfs and are kept byte for byte. Built-in styles are drawn approximately (no table borders or header underlines), and the Header Row toggle, other custom elements (second stripes, header/first-column cells) and Modify/Duplicate/Delete of table styles are missing |
| Styles | Cell Styles | partial | Real named styles: a cell's xf points at a `cellStyleXfs` entry through `xfId`, named in `cellStyles` (with `builtinId` for built-ins), and writes `applyX="0"` for the parts it inherits. The gallery has Excel's 47 built-ins (Good, Bad and Neutral; Data and Model; Titles and Headings; Themed Cell Styles 20%/40%/60% - Accent1-6 and Accent1-6; Number Format) with Excel's builtinIds, theme colours and tints, plus the workbook's custom styles. Applying a style sets only the parts it includes. **New Cell Style** takes the active cell's format with Number, Alignment, Font, Border, Fill and Protection to include; **Modify** changes the parts, fill and font colour, bold and italic (or takes the active cell's format), and cells that still follow the style update while parts set on the cell stay; **Duplicate** and **Delete** (cells return to Normal) work on the active cell's style. Custom styles, modified built-ins (`customBuiltin`) and `applyX` flags from files are kept. Title uses the theme's heading font (`<scheme val="major"/>`) and Headings 1 - 4 the body font, as Excel's built-in definitions do. Merge Styles is missing, Modify has no full Format Cells dialog, and style edits are not undone (the cells they change are) |
| Cells | Insert Cells (shift right or down, entire row or column) | yes | New. Moves the block with Cut and Paste, so formulas follow the cells, in one undo step. A table in the shifted cells moves whole (range, autofilter, totals row, columns, query binding; structured references keep working). Shifting down inside a table adds table rows with its calculated columns; shifting right adds fields named Column1, Column2 and so on. A shift that would split a table, including one that pushes a table's cells across another table, is refused with Excel's message. Sheets also refuses to resize a table with a query, XML map, sort state or totals formula (it can move one), and to shift a filtered table |
| Cells | Delete Cells (shift left or up, entire row or column) | yes | New. References to deleted cells become #REF!, and ranges in the shifted band shrink or move, as in Excel. A table in the shifted cells moves whole. Deleting data rows or columns inside a table removes them from the table; structured references to a deleted column become #REF!. Partial overlaps that would split a table are refused with Excel's message. Deleting the totals row removes it, as turning Total Row off does. Deleting every data row keeps one empty data row, above the totals row if there is one, so the cells below move up one row less than were deleted; with a totals row Excel 16 also leaves a blank row under it, so the cells below move up one row less again, and Sheets does the same. Deleting a table's header row, every column, its only data row, or cells that reach past its edge, is also refused: Excel's result there is not checked yet (`verify-workbook.sh --table-shift` compares them) |
| Cells | Insert or delete sheet rows and columns | yes | |
| Cells | Row Height, Column Width | partial | Taller, Shorter, Wider, Narrower steps and header drag |
| Cells | AutoFit Row Height and Column Width | yes | Under **Cells**, or double-click a header border. Widths use the grid's font metrics |
| Cells | Hide & Unhide rows, columns, sheets | yes | |
| Cells | Rename Sheet, Move Sheet | yes | |
| Cells | Move or Copy Sheet, Tab Color | yes | New. **Cells → Move or Copy…** places the sheet before any tab, with **Create a copy**. Copies keep cells, formats, sizes, merges, rules and validation; charts, PivotTables, notes and links stay on the original. Tab colors save in XLSX |
| Cells | Protect Sheet, Lock Cell | yes | |
| Cells | Format Cells | yes | |
| Editing | AutoSum (Sum, Average, Count, Max, Min) | yes | |
| Editing | Fill (Down, Right, Up, Left, Series, Flash Fill) | yes | |
| Editing | Clear Contents, Clear Formats | yes | |
| Editing | Clear All, Clear Comments, Clear Hyperlinks | yes | New. **Home → Clear** opens Clear All, Clear Formats, Clear Contents, Clear Comments and Notes, Clear Hyperlinks and Remove Hyperlinks, each one undo step over every selected area. Clear All empties contents, formats, links, notes and threaded comments; Clear Hyperlinks keeps the blue underlined look, as Excel keeps the Hyperlink style, and Remove Hyperlinks also clears the linked cells' formats. Clear All and Clear Formats take conditional formats off the cleared cells, as Excel does: a rule's range keeps the other cells (A1:A10 becomes A1:A4 A6:A10) and a rule with no cells left is deleted. This covers Sheets' own rules, imported rules, data bars, icon sets, color scales and x14 extension rules; formulas keep pointing at the same cells. Only rules Sheets cannot read keep their ranges |
| Editing | Sort & Filter | yes | On the Data tab and the Home key tips |
| Editing | Find, Replace, Go To, Go To Special | yes | |
| Editing | Select Objects | partial | New. **Home → Find → Select Objects** selects every visible picture, shape, text box and group on the sheet at once, ready for Align, Group or Delete. Excel's pointer mode that draws a selection rectangle is missing |
| Editing | Selection Pane | partial | New. **Find → Selection Pane** (also on Page Layout and Shape Format) lists the objects top first; a name selects it, **Hide**/**Show** sets the cNvPr hidden attribute, **Show All**, **Hide All** and **Rename** work, each undoable and saved. It is a command row, not a side pane, lists no charts and cannot drag to reorder |
| Analysis | Analyze Data | partial | New, and different from Excel. Excel sends the data to Microsoft's online AI service; Sheets works the insights out on this computer with fixed rules, so the same data always gives the same cards in the same order, and nothing leaves the computer. **Home → Analyze Data** reads the selection (or the region around the active cell), which needs distinct headers, a number column and two rows of data, and shows up to four ranked insights and two suggestions, each as a card with one action. Outliers: values of each of the first three number columns outside Tukey's fences, 1.5 × IQR past the quartiles (QUARTILE.INC); **Select Cells** selects them. Trend: the first number's totals by year (or month, within one year) along the first date column, when the last period differs from the first by at least 5% of their mean; it inserts that PivotTable. Top and bottom categories: the largest and smallest totals of the first number column by each of the first two text columns, scored by how far they are from an even split; each inserts that PivotTable. Outliers rank first, then the rest by score. Then a suggested PivotTable (the first Recommended PivotTable) and chart (the first Recommended Chart). PivotTables go on a new sheet in one undo step. Questions in natural language, more insight kinds, and charts for each insight are missing |

## Insert

| Group | Command | Status | Notes |
|---|---|---|---|
| Tables | PivotTable | yes | Rows, columns, values, date groups, slicer |
| Tables | Recommended PivotTables | partial | New. **Insert → Recommended PivotTables** (after PivotTable) reads the selection, or the data region around a single cell, and suggests up to five PivotTables from the kinds of its columns, as Excel does: the first number field summed by each of the first two text fields, the same sum by a date field grouped by years (by months when every date is in one year), the second number field by the first text field, and a count by category. Headers must be present and distinct. A preview of each shows its first rows; choosing one, in the preview or on the ribbon, puts the PivotTable at A3 of a new sheet named like Excel's (Sheet2). It is a full PivotTable, so the Field List, Refresh and GETPIVOTDATA work on it, and it saves as PivotTable parts that Excel refreshes on open. Undo removes the new sheet in one step until you edit it. Excel's blank-PivotTable button, its wider set of layouts (several values, column fields, averages) and the dialog's live field preview are missing |
| Tables | Table | yes | Calculated columns, totals, styles |
| Illustrations | Pictures, Shapes | partial | **Pictures** inserts a PNG or JPEG from a file at its own size (at most 480 by 360) at the selected cell. **Shapes** offers Rectangle, Rounded Rectangle, Oval, Line, Arrow and Block Arrow. Click an object to select it: drag to move it, drag a corner to resize it, press Delete or use **Shape Format → Delete**. **Shape Format → Apply Text** sets a shape's text. Each step undoes on its own. Pictures and shapes from the file are drawn at their anchors and scroll and zoom with the sheet. A selected object has a rotation handle above it: drag it to turn the object (Shift snaps to 15°), saved as `a:xfrm rot`. **Shape Format → Format Pane** opens Format Shape: Fill (No fill, Solid fill with a hex colour and transparency, saved as `a:solidFill` with `a:alpha`), Line (No line, Solid line with a colour, width in pt and eight dash types, saved as `a:ln w` and `a:prstDash`), and Size & Properties (height and width in inches or cm, Lock aspect ratio, rotation in degrees, and Move and size with cells / Move but don't size / Don't move or size, saved as `xdr:twoCellAnchor editAs`). OK is one undo step; a loaded object keeps the rest of its XML, and a one-cell or absolute anchor from a file is written anew as a two-cell anchor when its placement changes. Corner drags keep the ratio of objects whose aspect is locked (new pictures are). **Shape Styles** offers Colored Fill - Accent 1 to 6 and Colored Outline - Accent 1 to 6 from the workbook theme, written as explicit `srgbClr` fills, outlines and text colours rather than `xdr:style` references, since every Excel opens those without repair; applying a style resets the dash and transparency, and a loaded shape keeps its text colour. For pictures, **Crop** turns corner drags into crops that keep the picture still, as in Excel, saved as `a:srcRect` (negative values leave a margin); **Reset Crop** gives back the whole picture. Pictures draw turned at any angle, cropped and flipped from a resampled copy with transparent corners. Text inside a shape cannot turn (see Rotate). Gradient, picture and pattern fills, line ends and compound lines, effects, Format Shape's Text Options and Alt Text tab, the Shape Styles gallery's other rows, crop to shape and aspect-ratio crops are missing |
| Illustrations | Icons | partial | New. **Insert → Icons** opens Insert Icons with 402 Lucide icons (ISC licence) in 22 categories, a search over names and tags, and several picks at once. Each icon goes in one inch square at the selected cell as Excel inserts one: a picture whose `a:blip` is a PNG fallback with the SVG in an `asvg:svgBlip` extension. Sheets draws the SVG (paths, basic shapes, transforms, fills and strokes), not the fallback. **Shape Format → Graphics Fill** recolours the SVG and writes a new fallback. Excel's own SVG icons read, draw, recolour and keep their XML. Excel's online icon library, Stock Images, Graphics Outline and Convert to Shape are missing; SVG gradients, masks, filters and text are not drawn |
| Illustrations | SmartArt | partial | New. **Insert → SmartArt** opens Choose a SmartArt Graphic with Basic Block List, Vertical Bullet List, Basic Process, Basic Cycle and Hierarchy. The graphic is an `xdr:graphicFrame` whose `dgm:relIds` name the data model, layout, quick style and colour parts, with the `dsp:drawing` cache that Excel and other readers show. **Shape Format → Text Pane** edits, adds, deletes, moves, promotes and demotes nodes in one undo step; **Change Layout** keeps the nodes. Sheets lays its five layouts out itself. SmartArt of other layouts draws its cache and keeps its parts byte for byte. SmartArt Styles, Change Colors, per-shape formatting, pictures in nodes and the other layouts' own layout are missing |
| Illustrations | Screenshot | partial | New. **Insert → Screenshot** only explains that Sheets cannot capture other windows or the screen (the UI package captures only Sheets' own window) and suggests Insert → Pictures with a saved screenshot. Nothing is ever captured. Cell pictures from IMAGE work |
| Charts | Column, Bar, Line, Pie, Area, Scatter, Bubble, Radar, Doughnut, Combo | yes | |
| Charts | Recommended Charts | partial | **Insert → Recommended Charts** suggests three to five types from the selection: one series with labels gives column, line, pie, bar and doughnut; labels with several series give clustered column, line, bar and area; two number columns give scatter; label columns before one number column (a hierarchy) give treemap, sunburst and column; one number column gives histogram, box and whisker and Pareto. A single cell uses its current region. No previews and no All Charts tab |
| Charts | Waterfall, Histogram (and Pareto), Box & Whisker, Treemap, Sunburst, Funnel | partial | **Insert → Charts → Place on This Sheet**. Excel's default layouts: waterfall without totals, automatic histogram bins (Scott's rule), treemap and sunburst from the label columns. Saved as chartex parts with style and color parts. Whether Excel opens the saved files has not been verified yet. Bins, quartile method, axis titles and colors cannot be edited |
| Charts | Maps | partial | New. **Insert → Charts → Place on This Sheet → Filled Map** from region names (countries or US states, by name, common alias or ISO code; an optional outer column such as the country) and one column of values. Sheets cannot ask Bing, so it matches names against bundled Natural Earth 1:110m outlines (public domain) with no network access: most rows decide whether the map shows countries or US states, rows it cannot place are named in a warning, and a selection with none is refused with Excel's "Map charts can't be created from this data". Drawn with Excel's sequential two-colour fill, a legend and the series name as title, and regions without data in grey. **Chart Design → Map Projection** cycles Automatic (Albers for US states, Miller for countries), Mercator, Miller, Robinson and Albers, and **Map Area** cycles Automatic, Only regions with data and World. Saved as a chartex `regionMap` part with `cx:geography` (en-US, attribution Natural Earth) and a clear `cx:geoCache` holding each region's entity ID and pcaRings outline. Filled maps Excel wrote open with their geoCache outlines when the cache is in clear form or decodes to it; otherwise the bundled outlines are drawn. Their parts are kept byte for byte until edited. No data labels, custom colours, diverging scales, Alaska and Hawaii insets, or region names finer than US states. `scripts/verify-workbook.sh --filled-map` has not been run in Excel yet |
| Charts | PivotChart | partial | **Insert → PivotChart** (or **PivotChart** on the PivotTable ribbon) on a PivotTable adds a clustered column chart beside it, as Excel does; Bar, Line, Pie, Area, Doughnut and Radar can be chosen instead, and XY (Scatter), Bubble and Stock are refused as in Excel. Its series are the PivotTable's laid-out cells: one per innermost column item (or the value column), over the innermost row items. It saves as an Excel PivotChart: `c:pivotSource` names `[Book.xlsx]Sheet!PivotTable1` with its `fmtId`, `c:pivotFmts` has one entry per series, the field buttons are on (`c14:pivotOptions`), and the PivotTable's `chartFormat` counts past the fmtIds. The chart follows its PivotTable when fields change in the Field List, a report filter changes (the filter button on the PivotTable ribbon steps the first filter through its items and back to (All)), a slicer picks items, Refresh runs, or the change is undone. PivotCharts in Excel files open with their series drawn; their XML is kept byte for byte until their PivotTable's layout changes, when only the series are rewritten. Their data ranges cannot be chosen (Select Data is hidden), as in Excel. Missing: multi-level categories (several row fields in compact or outline form, which Sheets refuses to chart), field buttons drawn on the chart, the PivotChart Analyze tab, PivotCharts on another sheet than their PivotTable following it, and a filter drop-down. `scripts/verify-workbook.sh --pivotchart` has not been run in Excel yet |
| Sparklines | Line, Column, Win/Loss | partial | **Insert → Sparklines** uses the selection as the data range and puts one sparkline per row just right of it (below a single column). **Clear Sparklines** removes those in the selection. Both undo in one step. Saved and read as x14 sparklineGroups. Sparklines and their data ranges move with row and column inserts and deletes, Insert and Delete Cells, and cut and paste (also to another sheet); one whose cell or whole data range is deleted is removed. Data on another sheet is drawn. High, low, first, last, negative and marker points, the axis and rgb, indexed and theme colors (with tints) from the file are drawn and kept; the Sparkline tab to edit them, axis scaling, line weight and empty-cell options are missing |
| Filters | Slicer | partial | A PivotTable Sheets made gets one linked slicer. Slicers Excel wrote open with their settings and filter: several slicers on one PivotTable filter together (AND across fields), one slicer connected to several PivotTables on a shared cache filters them all, and a table slicer (`x15:tableSlicerCache`) hides table rows through the table's AutoFilter. Each slicer shows under the ribbon with its caption, **Multi-Select**, **Clear Filter** and its buttons in the Columns count and button height from the file, coloured by its light style (SlicerStyleLight1 to 6); Ctrl-click adds or removes an item. Items with no data are greyed and moved last, greyed in place or left alone as `crossFilter` says, or hidden with `slicerCacheHideItemsWithNoData`. Caption, sort order, items with no data, style, columns and button height can be changed and are saved; picks rewrite the cache's `s`/`nd` flags and the PivotTables' hidden items, with `refreshOnLoad` on the pivot cache. Unchanged slicer parts stay byte for byte. Inserting new slicers on tables or more fields, undo of a pick, button width, dark and other styles, and pivots Sheets cannot model are missing. `scripts/verify-workbook.sh --slicers2` has not been run in Excel yet |
| Filters | Timeline | partial | New. **Insert → Timeline** (at the end of the tab) on a PivotTable Sheets made whose first field is dates adds a timeline. It shows under the ribbon with YEARS, QUARTERS, MONTHS and DAYS, period tiles with ‹ and ›, **Extend** (the next tile widens the range) and **Clear Filter**; a pick filters the PivotTable's source rows by date, with undo. Timelines in a file are read and drawn, and their parts are kept byte for byte until the level or selection changes; then the timeline and its cache are rewritten. A range across several tiles can be set (`tl:span`), but not yet by dragging the pointer. Sheets does not refilter an imported PivotTable, new timelines are not saved to the file yet, and there is one timeline per sheet. See [FIDELITY.md](FIDELITY.md#timelines) |
| Links | Link | yes | |
| Comments | Comment (threaded) | yes | **Insert → Comment** (after Link) adds a threaded comment to the active cell, or a reply when the cell has a thread, as **Review → New Threaded Comment** does |
| Text | Text Box | partial | Inserts a white box with a gray outline at the selected cell; type its text in **Shape Format**. Text is one font and size; rich text and fonts from the file are drawn plain |
| Text | Header & Footer | partial | New. Opens the editor (and Page Layout view, as in Excel) with left, centre and right boxes for the header, footer and, when turned on, the first-page and even-page versions. Buttons insert Page Number, Number of Pages, Date, Time, File Path, File Name, Sheet Name, Bold, Italic and Underline, and common presets; fields show as `&[Page]` like Excel's dialog. Different First Page, Different Odd & Even Pages, Scale with Document and Align with Page Margins. OK is one undo step. Saved and read as `<headerFooter>` with Excel's codes (`&L &C &R`, `&P &N &D &T &F &A &Z`, `&"font,style"`, size, `&B &I &U &S`, `&K` colours). Print preview and printed or PDF pages draw them in the page margins with live page numbers; the Print pane sample shows them. Pictures in headers (`&G`) and theme colours are not drawn, and a whole section prints in its first run's font |
| Text | WordArt | partial | New. **Insert → WordArt** opens a gallery of 15 styles (fills, outlines, shadows, glows, reflections and gradients, as in Excel) that inserts a text box reading "Your text here" at the selected cell; replace the text in **Shape Format**, where **WordArt Styles** restyles it. Saved and read as DrawingML run properties (`a:solidFill`/`a:gradFill`, `a:ln`, `a:effectLst`); Excel's WordArt keeps its XML when only the text changes. Fill, outline and shadow are drawn; glow and reflection are approximated. Transform (warp) effects, bevels, 3-D and per-character styles are not drawn or edited |
| Text | Signature Line | partial | New. **Insert → Signature Line** opens Signature Setup (suggested signer, title, e-mail, instructions, allow comments, show sign date) and inserts the unsigned line Excel shows: an X, the line, and the signer's name and title. Saved as Excel's VML picture with `o:signatureline` and a metafile picture; lines in a file are read and drawn and their parts kept byte for byte. Sheets cannot sign or show signatures; sign it in Excel |
| Text | Object | partial | New. **Insert → Object** offers Create from File: the chosen file (4 MB at most) is embedded as a Packager object shown as an icon with its name, saved as `oleObjects` with an `embeddings/` part and a metafile icon. Embedded objects in a file are read, drawn as their icon or class name (Sheets does not paint metafile previews) and kept byte for byte; a click only names the object. Sheets never opens or runs an embedded object. Create New (which needs the other program) and linking are missing |
| Symbols | Symbol | partial | New. **Insert → Symbol** (at the end of the tab) opens a grid of Latin-1, Greek, Currency, Arrows, Math Operators, Box Drawing and Dingbats, searchable by name (for the named characters), the character, its code (U+00E9 or 00e9) or block, with paging and the last 16 symbols used. Insert puts the symbol at the cursor in the cell editor, or replaces the active cell (one undo step). Fonts and subsets, the Special Characters tab, character code entry in other bases, AutoCorrect and Shortcut Key are missing |
| Symbols | Equation | partial | New. **Insert → Equation** opens Insert New Equation and a gallery (Area of Circle, Binomial Theorem, Expansion of a Sum, Fourier Series, Pythagorean Theorem, Quadratic Formula, Taylor Expansion and two trig identities). Type in **Shape Format** in linear format (`x^2+y^2=r^2`, `a/b`, `\sqrt(x)`, `\pi`, `\sum_(i=1)^n`) and **Apply Equation**; the equation updates as you type. Fractions, superscripts, subscripts, radicals, delimiters, large operators and function names are drawn. Saved as Office Math (`a14:m` with `m:oMathPara`) in `mc:AlternateContent` with a text fallback; Excel's equations read back as linear format. Matrices, accents, equation arrays and the Ink and Professional (built-up) editors are missing |
| Cells | Row Above, Column Left, Worksheet | yes | Also on **Home → Cells**, where Excel puts them: Insert Sheet Rows, Insert Sheet Columns and Insert Sheet, beside Delete Sheet Rows and Delete Sheet Columns. Insert Sheet (and the Worksheet key tip and the Mac Insert menu) adds a blank sheet named like Excel's (Sheet2) before the active sheet |

## Page Layout

| Group | Command | Status | Notes |
|---|---|---|---|
| Themes | Colors | partial | New. **Page Layout → Colors** offers Office (2023+), Office 2013 - 2022, Office 2007 - 2010, Grayscale, Blue, Green, Marquee and Paper, copied from Excel's built-in theme files. Cells with theme colours recolour; one undo step; saved in the theme part. **Fill Color** and **Font Color** show the ten theme colours and, one row at a time, their five tints as in Excel's grid. Custom colour sets are missing |
| Themes | Fonts | partial | New. **Page Layout → Fonts** sets the theme's heading and body fonts (Office, Office 2013 - 2022, Office 2007 - 2010, Arial, Georgia), undoable and saved. Fonts with `<scheme val="major"/>` or `"minor"/>` (Normal is minor) keep their scheme per cell format and follow the theme: changing Fonts or Themes redraws them in the new face in the same undo step, while cells with a typeface chosen by name stay, and saving writes the theme's faces with the scheme (untouched font records are kept byte for byte). **Home → Font** lists the theme's faces first, as "Aptos Display (Headings)" and "Aptos Narrow (Body)"; picking Arial, Times New Roman or Courier New drops the scheme, as in Excel. The grid can only draw Arial, Times New Roman and Courier New, so theme faces such as Aptos, Calibri, Cambria, Georgia or Trebuchet MS draw in the default face; Custom Fonts is missing. `--theme-fonts` (desktop Excel) has not been run yet |
| Themes | Themes | partial | New. **Page Layout → Themes** applies a whole theme: Office, Office 2013 - 2022, Office 2007 - 2010, Facet, Badge, Berlin and Vapor Trail, with the colours, heading and body fonts and effect scheme Office ships for each. Theme colours in cells, borders, conditional formats, sparklines, tabs and charts recolour, and theme fonts in the styles part are renamed on save. One undo step across all sheets; saved as the theme part (`a:theme` name, colour, font and format schemes and the theme family) and read back. Theme fonts follow the theme as under Fonts, drawn in their face when the grid has it (Arial, Times New Roman, Courier New). Excel's other built-in themes, Browse for Themes and Save Current Theme are missing |
| Themes | Effects | partial | New. **Page Layout → Effects** switches the effect scheme (`a:fmtScheme`) among Office, Office 2013 - 2022 and Office 2007 - 2010 without touching colours or fonts; one undo step, saved in the theme part and recognised on reopen. Sheets draws no shape effects, and Excel's other effect schemes (Subtle Solids, Glossy and so on) are missing |
| Page Setup | Margins, Orientation, Size | yes | In the Print pane |
| Page Setup | Print Area | yes | |
| Page Setup | Breaks | yes | Insert, Remove and Reset All; saved as rowBreaks and colBreaks, and shifted by row and column inserts |
| Page Setup | Background | partial | New. **Background** picks a PNG or JPEG that is tiled behind the cells at its own size (scaled with zoom) and never printed; **Delete Background** removes it. Both undo. Saved and read as the worksheet `<picture r:id>` with an image part. Gridlines are not drawn over the picture |
| Page Setup | Print Titles | yes | |
| Scale to Fit | Width, Height, Scale | yes | Saved as pageSetup scale, fitToWidth and fitToHeight with fitToPage |
| Sheet Options | Gridlines and Headings (view and print) | partial | Print gridlines and view gridlines; no headings toggle |
| Arrange | Bring Forward, Send Backward, Bring to Front, Send to Back | partial | New. On **Page Layout** and **Shape Format**; move the selected pictures, shapes, text boxes and groups one step or all the way. The order is the anchor order in the drawing part and is saved that way (new objects too). Charts are not in this order: they draw above the other objects and keep their place in the file |
| Arrange | Selection Pane | partial | See Home → Editing |
| Arrange | Align | partial | New. **Align** → Align Left, Center, Right, Top, Middle, Bottom for two or more objects, Distribute Horizontally and Vertically for three or more (the outer objects stay, the gaps become equal). Ctrl+click or Shift+click picks several objects; each gets an outline. Objects align by their unturned frames; Snap to Grid and Align to Sheet are missing |
| Arrange | Group | partial | New. **Group** makes an `xdr:grpSp` whose child space is its own box; **Ungroup** puts the members back at their places (turned with a turned group). Groups from files load, draw their members and move and size as one. A group picked with other objects becomes a group in the group, saved as a nested `xdr:grpSp` in its own child space, and nested groups from files load, draw and save. Ungrouping an outer group gives back the inner group. **Regroup** makes the group the last Ungroup took apart again, under its old name, if each of its objects is still on the sheet. A turned group draws turned, its members turned about its center (and groups in groups about theirs); a group's flips are kept and saved but not drawn. Charts in groups are missing |
| Arrange | Rotate | partial | New. **Rotate** → Rotate Right 90°, Rotate Left 90°, Flip Vertical, Flip Horizontal, saved as xfrm rot, flipH and flipV. The rotation handle turns an object freely (Shift snaps to 15°), and Format Shape's rotation box stands in for More Rotation Options. Turned rectangles, ellipses, arrows, lines and pictures draw at any angle (pictures from a turned copy of their pixels). Glyphs cannot turn, so text turned near 90° or 270° stacks its characters and other angles keep it level |

## Formulas

| Group | Command | Status | Notes |
|---|---|---|---|
| Function Library | Insert Function | yes | New. Shift+F3, **fx** or **Formulas → fx Insert Function**: search names and descriptions, pick a category, read the argument hint, insert the call. Remembers the last ten |
| Function Library | AutoSum | yes | |
| Function Library | Recently Used, Financial, Logical, Text, Date & Time, Lookup, Math, More | yes | New. **Formulas → Function Library** opens Insert Function at that category |
| Defined Names | Name Manager, Define Name | yes | Workbook and sheet scope |
| Defined Names | Use in Formula | yes | New. **Formulas → Use in Formula** lists the names the active sheet can use, sorted, with its own sheet-scoped names in place of workbook names of the same name. A name starts `=Name` in the active cell, or goes in at the cursor while a formula is edited. **Paste Names: Paste List** writes each name and what it refers to from the active cell down, in one undo step. Names also appear in completion |
| Defined Names | Create from Selection | yes | Top row, left column, bottom row and right column labels; spaces and symbols become _, names that look like numbers or cell references get a _; workbook scope; one undo step |
| Formula Auditing | Trace Precedents, Trace Dependents, Remove Arrows | yes | |
| Formula Auditing | Show Formulas | yes | |
| Formula Auditing | Error Checking | yes | |
| Formula Auditing | Evaluate Formula | yes | |
| Formula Auditing | Watch Window | yes | |
| Calculation | Calculate Now | yes | |
| Calculation | Calculate Sheet | yes | Shift+F9. Formulas that read other sheets update with it |
| Calculation | Calculation Options (Automatic, Automatic Except for Data Tables, Manual) | yes | New. Saved as calcPr in XLSX. In Manual, entered formulas calculate and others wait; the status bar shows **Calculate** |

## Data

| Group | Command | Status | Notes |
|---|---|---|---|
| Get & Transform | From Text/CSV, From Table/Range | partial | See [Get & Transform](EXTERNAL_DATA.md#get--transform-power-query) |
| Get & Transform | From Web | partial | New. Basic mode only: enter a URL, then the Navigator lists the page's HTML tables (thead, tbody, th, td, colspan, rowspan and entities; nested tables are skipped and nothing on the page runs), or the CSV or JSON document the URL returns, each with a preview. **Load** adds the query Excel writes (`Web.Page(Web.Contents(…))` with `Data0 = Source{0}[Data]`, `Csv.Document(Web.Contents(…))` or `Json.Document(Web.Contents(…))`, then Changed Type) on a new sheet, and saving writes it to the DataMashup part with its connection and query table. The first connection to a host asks **Allow once**, **Always allow for this host** (HTTPS only, kept in Sheets' preferences, never in the workbook) or **Cancel**; http:// asks separately. Requests are GET only, with no credentials, 10 MB and 30 seconds at most, and no redirects to another host. They run through the system curl because Blood's TLS is unaudited. Advanced mode, authentication and the Web View are missing. Not yet checked in Excel: the lab's Power Query is blocked by DPAPI (tests/README.md). See [From Web](EXTERNAL_DATA.md#from-web) |
| Get & Transform | From Picture | partial | New. The button says Sheets does not support it: Excel reads the picture with an online text recognition service, and Sheets works offline |
| Get & Transform | Recent Sources, Existing Connections | partial | New. **Existing Connections** lists the workbook's connections (from xl/connections.xml) and tables with name and description. **Table** loads the choice at a cell you enter (Existing worksheet) or on a new sheet; **Only Create Connection** adds a connection-only query for a table. Inserting runs the Power Query refresh, so a text file, database or web source asks **Allow** or **Deny** first; database sources still cannot connect. The loaded table is saved as values, like other queries made in Sheets. PivotTable Report is missing. **Recent Sources** lists the text files and workbooks you imported from, kept in Sheets' preferences (kind and local path only, never in the workbook). A text source starts the From Text/CSV import; a workbook asks before it opens. See [Connections](EXTERNAL_DATA.md#connections) |
| Queries & Connections | Refresh All, Queries & Connections | partial | |
| Queries & Connections | Edit Links | partial | New. **Data → Queries & Connections → Edit Links** lists the workbook's links to other workbooks with Source, Type (Worksheet, DDE or OLE), Update (M: Sheets uses the values saved with the workbook) and Status, and the location of the selected source. **Change Source** points the link at another path, saved as the link part's externalLinkPath target; the saved values stay until the file is refreshed in Excel. **Break Link** asks first, then turns every formula that uses the link, on every sheet and including spilled results, into its saved value in one undo step; once nothing uses the link it leaves the list and is removed from the file on save. **Open Source** opens the linked workbook in place of this one (after the save prompt). **Check Status** shows OK or Error: Source not found. Sheets reads no other file, and does not look whether one exists, until you allow that file, as Power Query asks; the permission lasts for the session. Update Values, Startup Prompt and changing a DDE or OLE link are missing. A broken link with other links after it stays in the file unused, because removing it would renumber the others; defined names that use a link are kept as they are |
| Queries & Connections | Properties | partial | New. Connection name, description, background refresh, refresh every N minutes, refresh when opening the file, save password (the password itself is never shown, and turning it off removes it from the connection string), command text or text file, and the query table's Adjust column width and Preserve cell formatting. A save changes only the attributes you changed, in schema order, and keeps unknown attributes and child elements. Periodic refresh never reads a source you have not allowed and stops while a request is open or denied. Refresh on open waits for Refresh All. The Definition tab's connection string, Used In and OLAP settings are missing |
| Data Types | Stocks, Geography | partial | Saved entity values and fields |
| Sort & Filter | Sort A to Z, Sort Z to A, Sort | yes | |
| Sort & Filter | Filter, Clear, Reapply | yes | |
| Sort & Filter | Advanced Filter | yes | In place or copied to another location, with unique records; criteria follow DSUM rules |
| Data Tools | Text to Columns | yes | |
| Data Tools | Flash Fill | yes | |
| Data Tools | Remove Duplicates | yes | |
| Data Tools | Data Validation | yes | |
| Data Tools | Circle Invalid Data | yes | |
| Data Tools | Consolidate | partial | Sum, Count, Average, Max, Min and Product over ranges on any sheet, by position or by top-row and left-column labels; values are written at the active cell in one undo step. Create links to source data is missing |
| Data Tools | Relationships, Manage Data Model | partial | New. **Relationships** lists the workbook's relationships (Status, Table, Column, Related Table, Related Column) with **New…**, **Edit…**, **Activate**/**Deactivate** and **Delete**. Create Relationship checks as Excel does: both columns must exist, the related column must hold unique values (when only the first column is unique the sides are swapped), the types must match, the pair must not exist already, and no circular chain is allowed; a second path between two tables is added inactive. Creating one adds both tables to the Data Model. **Manage Data Model** lists the model tables with a preview of the first rows, a diagram-style list of the relationships (many *───1 one), Add and Remove Table, and **PivotTable**, which builds a multi-table PivotTable on a new sheet: the row field can come from any model table and the summed field from the fact table, reached through active relationships the way Power Pivot filters by default (one direction, chains allowed, unmatched keys under (blank)); unrelated tables show Excel's "Relationships between tables may be needed". **Insert → PivotTable → Add this data to the Data Model** adds the table at the active cell. Refresh rebuilds it from the tables. There is no DAX engine: calculated columns, measures, hierarchies, many-to-many and both-direction filters are missing. Workbooks with an Excel Data Model open with the relationships read from `x15:modelRelationships` (shown read-only), and `xl/model/item.data`, its connections and the `x15:dataModel` extension are kept byte for byte. A model Sheets makes is written as `x15:dataModel` (modelTables, modelRelationships) under a Sheets extension URI, and the PivotTable is saved as a regular cache of the merged rows (not refreshed on open), because Excel cannot load a model without the VertiPaq `item.data` that Sheets cannot write; Excel opening it without repair is not yet checked (`verify-workbook.sh --data-model`). See [Data Model](EXTERNAL_DATA.md#data-model) |
| Forecast | What-If Analysis (Scenario Manager, Goal Seek, Data Table) | yes | |
| Forecast | Forecast Sheet | partial | New. **Data → Forecast Sheet** (at the end of the tab) reads the timeline and values from a two-column selection and opens Create Forecast Worksheet: Forecast End (default a third of the history past the last point), Timeline and Values ranges, Confidence Interval (95%), Seasonality (Detect Automatically or Set Manually), Fill Missing Points Using (Interpolation or Zeros), Aggregate Duplicates Using (Average, Count, CountA, Max, Median, Min, Sum) and Include forecast statistics. Create adds a sheet named like Excel's (Sheet2) with Table1: the timeline and values sorted by time, Forecast, Lower and Upper Confidence Bound columns with `=FORECAST.ETS(A14,$B$2:$B$13,$A$2:$A$13,1,1)` and `=C14-FORECAST.ETS.CONFINT(A14,$B$2:$B$13,$A$2:$A$13,0.95,1,1)` as Excel writes them, the statistics table (`FORECAST.ETS.STAT`, Alpha to RMSE) in G:H and a line chart with the four series. Undo on the new sheet removes it in one step. The column chart, Forecast Start and the live preview are missing; see [FIDELITY.md](FIDELITY.md#forecast-sheets) |
| Outline | Group, Ungroup | yes | |
| Outline | Subtotal | yes | Inserts SUBTOTAL rows and a grand total, builds the outline; Replace and Remove All |
| Analyze | Solver | partial | Linear, integer and bounded nonlinear models |

## Review

| Group | Command | Status | Notes |
|---|---|---|---|
| Proofing | Workbook Statistics | yes | End of sheet, cells with data, tables, PivotTables, formulas, charts, sparklines and notes for the sheet; sheets, the same totals, defined names and macros for the workbook |
| Proofing | Spelling, Thesaurus | yes | New. **Review → Spelling** (F7) checks text constants (not formulas, numbers, logicals or errors) row by row from the active cell to the end of the sheet, then wraps to A1, or only the selected cells when more than one is selected. The dialog shows the word Not in Dictionary (editable), up to eight suggestions by edit distance, Ignore Once, Ignore All, Add to Dictionary, Change and Change All, and ends with "The spelling check is complete for the entire sheet." (or "for the selected cells."). Change and Change All rewrite the word inside the cell text, each in one undo step, and keep the case of each occurrence. Ignore words in UPPERCASE, Ignore words that contain numbers and Ignore Internet and file addresses are on by default, as in Excel. The dictionary is a bundled American English list (SCOWL size 60, 120,839 words); Add to Dictionary and the options are saved with the app settings, not the workbook. **Review → Thesaurus** (Shift+F7) opens a pane with the meanings, synonyms and antonyms of the active cell's word, a search box, Look Up and Back; Insert puts the picked word in the active cell in place of the word looked up, in one undo step. The thesaurus (from WordNet) covers about 6,000 common words and their inflections; other words get spelling suggestions. VBA has `Range.CheckSpelling`, `Worksheet.CheckSpelling` (the dialog opens when the macro ends) and `Application.CheckSpelling(Word, , IgnoreUppercase)`. AutoCorrect, Undo Last, other languages, and checking notes, comments, charts, text boxes and headers are missing. Sources and licences: [PROOFING.md](PROOFING.md) |
| Accessibility | Check Accessibility | partial | New. **Review → Check Accessibility** opens a pane that checks every sheet and groups the issues as Excel does. Errors: Missing alternative text on pictures, shapes, groups and charts that are not marked decorative, and No header row specified for tables. Warnings: Merged cells, Default sheet name (Sheet1, Sheet2 and so on, for sheets with content) and Hard-to-read text contrast, the font colour against the fill below the WCAG 2 ratio (4.5:1, or 3:1 for 18 pt or 14 pt bold text). Clicking an issue selects the object or cells on its sheet. Quick fixes: Add alt text (the Alt Text dialog, also on Shape Format and Chart Design), Mark as decorative, Unmerge and Rename sheet. Alt text is saved as the object's cNvPr descr and decorative objects as Office's adec:decorative extension; both load and round trip. Hard-to-read fonts are not checked, as there is no agreed measure for them, nor are hyperlink text, conditional formats, table styles or hidden objects, and there are no Tips yet |
| Language | Translate | partial | New. **Review → Translate** explains that translation needs Microsoft's online Translator service and Sheets works offline, and points to the Translations table that the TRANSLATE function reads. The TRANSLATE and DETECTLANGUAGE worksheet functions are unchanged: they work on this computer, from a translation table and a local language detector ([OFFLINE_LANGUAGE.md](OFFLINE_LANGUAGE.md)); the Translator pane is missing |
| Comments | New Comment, Delete, Previous, Next, Show Comments | partial | Built on notes. New Comment opens the note editor, Delete removes every note in the selection in one undo step, Previous and Next walk notes row by row, and Show Comments toggles a pane listing the sheet's notes in that order. Threads have their own commands (next row) |
| Comments | New Threaded Comment, Reply, Resolve or Reopen, Delete Thread, Convert to Comments | partial | New. At the end of the Review tab. A purple corner marks a thread (grey when resolved) and the red one a note. Selecting the cell opens a card under the formula bar with each comment's author, time (UTC) and text, and Reply, Resolve or Reopen and Delete Thread buttons. New Threaded Comment (Reply to Comment on a thread) opens a box; Enter posts. Delete Thread removes every thread in the selection, and Convert to Comments turns the sheet's notes into threads by their authors, each in one undo step. Comments carry the **File → Options → User name** (default "Author"), never the computer's account name. A cell holds a note or a thread, not both. Threads move with row and column inserts and deletes and with sort, not with cut and paste or Move or Copy Sheet. Editing a comment's text in the app, @mentions and Previous or Next for threads are missing |
| Notes | New, Edit, Delete, Previous, Next, Show or Hide | yes | |
| Protect | Protect Sheet, Unprotect Sheet | yes | |
| Protect | Protect Workbook | yes | Structure only, as in Excel 365 (Windows is gone); the optional password is saved as a SHA-512 hash in workbookProtection and asked for on unprotect |
| Protect | Allow Edit Ranges | partial | New. **Review → Allow Edit Ranges** (while the sheet is unprotected) lists the sheet's ranges and adds, modifies and deletes them, each with a Title, Refers to cells (such as `=$B$2:$C$5,$E$1`) and an optional password entered twice. Once the sheet is protected, locked cells in a range without a password can be edited; a range with a password asks for it the first time and stays open for the session. Passwords are stored as Excel 2013 and later store them: SHA-512 with a random 16-byte salt and 100,000 spins; files with the older 16-bit password are checked with that hash. Ranges are saved as `<protectedRanges>` right after `<sheetProtection>`, and ranges you do not change keep their XML byte for byte. Permissions for Windows users and groups and Paste permissions into a new workbook are missing |
| Protect | Lock Cell, Hide Formula | yes | Excel puts these on Format Cells → Protection |

## View

| Group | Command | Status | Notes |
|---|---|---|---|
| Sheet View | Keep, Exit, New, Options | partial | New. **View → Sheet View** opens the group: Default and each view of the sheet (the dropdown), then Keep, Exit, New and Options. New starts a Temporary View from what is shown; sorting (Sort ↑, Sort ↓, Custom Sort) and filtering then change only that view, and Keep names it View1, View2 and so on. Exit returns to Default and drops a Temporary View. Options lists the sheet's views to switch to, rename, duplicate or delete. Cell edits reach every view. A view sorts and filters the worksheet filter's range; sorting in a view turns that filter on if needed. Switching views applies the view's sort and filter again and clears Undo for the sheet, and inserting or deleting rows or columns is refused while a view is shown. Saved as `xl/namedSheetViews/namedSheetViewN.xml` related from the worksheet, with cells, hidden rows and the autoFilter always written in the Default order; Temporary Views are not saved. Views on table filters, colour or icon filters and other settings Sheets cannot apply open and keep their XML, but are not applied or changed. Formulas outside the filter range read the rows as shown |
| Workbook Views | Normal | yes | |
| Workbook Views | Page Break Preview | partial | Shows manual and estimated automatic breaks and grays cells outside the print area. Each sheet keeps its own view, saved as `view="pageBreakPreview"` on the sheet view and in custom views, and Page Layout view replaces it as in Excel. Excel's "Page 1" watermarks and dragging a break or the print area edge are missing |
| Workbook Views | Page Layout | partial | New. Saved as `view="pageLayout"` on the sheet view. Shows a ruler in inches from the left margin, the first page's header and footer in three boxes above and below the grid (click one to edit it) and gray gaps where pages break. The grid still scrolls as one sheet: pages are not drawn side by side with their own margins |
| Workbook Views | Custom Views | partial | New. Add, Show and Delete views. A view keeps each sheet's selection, zoom and view mode, and, when chosen, print settings with the header and footer, and hidden rows and columns; Show also moves to the sheet that was active. Saved and read as `<customWorkbookViews>`, `<customSheetViews>` and the `Z_<GUID>_.wvu.Rows` and `.wvu.Cols` names. Filter settings in imported views are kept but not applied; Add and Delete do not undo, as in Excel |
| Show | Gridlines | yes | |
| Show | Formula Bar, Headings, Ruler | partial | Formula bar expands and collapses; it cannot be hidden |
| Zoom | Zoom In, Zoom Out, 100% | yes | 10% to 400% as in Excel, in 10% steps; Ctrl+mouse wheel zooms by 15%. Saved as `zoomScale` on the sheet view and read back. Sheets has no Zoom dialog: the status bar has −, 100% and + |
| Zoom | Zoom to Selection | yes | Fits the selection to the grid (10% to 400%) and scrolls it to the top |
| Window | Freeze Panes, Freeze Top Row, Freeze First Column | yes | |
| Window | Split | partial | Splits above and left of the active cell into up to four panes and toggles off; replaces Freeze Panes and the reverse. Each pane scrolls on its own: panes in the same row share vertical scrolling and panes in the same column share horizontal scrolling (the mouse wheel over a pane scrolls it; sideways wheel for columns). Drag a bar to move it, drag it to the edge or double-click it to remove it. Saved as `<pane xSplit ySplit topLeftCell activePane state="split">` with a `<selection pane=...>` for each pane, and Excel files with a split open with it; Freeze Panes still saves as `state="frozen"`. The bars snap to row and column edges, xSplit and ySplit use Excel's default heading, row and column sizes, and a split in a second window (New Window) is kept but not saved from Sheets. `scripts/verify-workbook.sh --split` checks it in desktop Excel; it has not been run yet |
| Window | New Window, Arrange All, Hide, Unhide, View Side by Side, Switch Windows | partial | New. **All windows stay inside Sheets' one native window.** The UI runner can open more native windows, but it cannot place them and cannot tell which window a click came from, so a second workbook window is a second view drawn in the same window. **New Window** makes a view titled Book.xlsx:2 (the first becomes Book.xlsx:1); each window keeps its own active sheet, selection, scroll, zoom, frozen panes, view mode and gridlines, and edits show in every window. Only the active window has the full grid. **Arrange All** (Tiled, Horizontal, Vertical, Cascade; Windows of active workbook is always on, since Sheets opens one workbook per process) shows up to three other visible windows as read-only panes beside the grid (Tiled, Vertical) or below it (Horizontal); Cascade shows only the active window. A click in a pane makes that window active. **Hide** and **Unhide** (which lists hidden windows) work as in Excel, but Sheets keeps one window visible, so the last window cannot be hidden. **View Side by Side** shows the other window below the grid (with three or more it asks which); **Synchronous Scrolling** (on by default) moves both with the mouse wheel; **Reset Window Position** brings them back after Arrange All. **Switch Windows** lists the visible windows. Ctrl+W (File → Close) closes the active window while there are several. Saved as one `<workbookView>` per window in `<bookViews>` (activeTab, visibility, and xWindow, yWindow, windowWidth and windowHeight after Arrange All) and one `<sheetView workbookViewId="n">` per window on every sheet (tabSelected, showGridLines, zoomScale, view, topLeftCell, frozen pane and selection), and read back; windows nothing changed keep their XML. Per-window headings and Show Formulas are not separate yet. `scripts/verify-workbook.sh --windows` checks the result in desktop Excel; it has not been run yet |
| Macros | View Macros | yes | |
| Macros | Record Macro | partial | Records, as Excel's recorder writes them, selecting cells, typing values and formulas (as R1C1), Clear Contents, Bold, Italic, Underline, Number Format, fonts, font colours and fills (`With Selection.Font` and `With Selection.Interior` blocks), the ribbon borders (`With Selection.Borders(xlEdgeBottom)`), alignment, wrap, rotation, indent and merging (`With Selection` and `Selection.Merge`), row heights and column widths, inserting and deleting rows and columns, Sort A to Z, Sort Z to A and the Sort dialog (`Sort.SortFields`), Filter, filter by the selected value and Clear (`Selection.AutoFilter`, `AutoFilter Field:=`, `ShowAllData`), the fill handle and its Auto Fill Options, Fill Down and Fill Right, Copy, Cut, Paste, Paste Values, Paste Formats and Paste Formulas, Replace and Replace All, switching, adding, inserting and renaming sheets into a Sub in a standard module. Not recorded yet: the Format Cells dialog, cell styles, AutoFit, the filter drop-down lists, Transpose and the other Paste Special options, charts, tables and other objects. The status bar shows Recording and stops it. The Macros button opens the Macros dialog |

## Developer

| Group | Command | Status | Notes |
|---|---|---|---|
| Code | Visual Basic | yes | Edit, run and debug VBA in a sandbox |
| Code | Macros | yes | |
| Code | Record Macro, Use Relative References | partial | Records, as Excel's recorder writes them, selecting cells, typing values and formulas (as R1C1), Clear Contents, Bold, Italic, Underline, Number Format, fonts, font colours and fills (`With Selection.Font` and `With Selection.Interior` blocks), the ribbon borders (`With Selection.Borders(xlEdgeBottom)`), alignment, wrap, rotation, indent and merging (`With Selection` and `Selection.Merge`), row heights and column widths, inserting and deleting rows and columns, Sort A to Z, Sort Z to A and the Sort dialog (`Sort.SortFields`), Filter, filter by the selected value and Clear (`Selection.AutoFilter`, `AutoFilter Field:=`, `ShowAllData`), the fill handle and its Auto Fill Options, Fill Down and Fill Right, Copy, Cut, Paste, Paste Values, Paste Formats and Paste Formulas, Replace and Replace All, switching, adding, inserting and renaming sheets into a Sub in a standard module. Not recorded yet: the Format Cells dialog, cell styles, AutoFit, the filter drop-down lists, Transpose and the other Paste Special options, charts, tables and other objects. The status bar shows Recording and stops it. Use Relative References records `ActiveCell.Offset(1, 0).Range("A1").Select` and can be turned on or off while recording |
| Code | Macro Security | yes | Trust Center settings |
| Add-ins | Excel Add-ins | partial | New. **Developer → Add-ins → Excel Add-ins** lists add-ins with check boxes; **Browse…** adds an `.xlam` or `.xla` file and **Remove** takes one off the list. The list is kept in Sheets' preferences (`addins-v1.txt`: paths and two flags), never in a workbook. A checked add-in loads when Sheets starts: its project goes into the macro sandbox, its public Functions work as worksheet functions in every workbook (`=SheetsDouble(A1)`), and its macros appear in the Macros dialog as `'Tools.xlam'!Name`. Its Workbook_Open and Auto_Open run when you check it and at each start, but only for an add-in you checked in this dialog: **Browse…** adds a file unchecked (Excel checks it), and an add-in a macro installed (`AddIn.Installed = True`) loads untrusted, so its functions work without file, process, network or native access, its macros do not run and nothing runs on its own. Add-in code gets the same Trust Center permissions as workbook macros, and "Disable all macros without notification" turns it off. `Application.AddIns` and `AddIns2` list the add-ins (Count, Item, For Each, Name, Title, Installed); `Installed` can be set, and `AddIns.Add` is refused. **File → Save As → .xlam** saves the workbook as an add-in: a macro-enabled package whose workbook part has the content type `application/vnd.ms-excel.addin.macroEnabled.main+xml`, the type Excel writes. ECMA-376 and [MS-OFFMACRO2] list only the sheet and template types, and `<workbookPr>` has no add-in attribute, so `Workbook.IsAddin` (readable and settable in VBA) follows the content type. An opened .xlam shows as a workbook. Limits: add-in functions get argument values, with ranges as arrays, not Range objects, and cannot read cells themselves (Excel lets them read cells but not change them); formulas are saved as typed, without a link to the add-in file; `Application.Run` from a workbook macro into an add-in and **Automation…** are not supported. `scripts/verify-workbook.sh --xlam` checks a Sheets .xlam in desktop Excel; it has not been run yet |
| Add-ins | Add-ins (Office Store), COM Add-ins | partial | New. Both dialogs open and explain why they list nothing. Office Store add-ins are JavaScript web add-ins that need Office's add-in runtime and an online store. COM add-ins are native libraries that would run outside the macro sandbox, so Sheets does not load them |
| Controls | Insert (Form Controls) | partial | New. Button, Check Box, Option Button, Combo Box, List Box, Spin Button, Scroll Bar, Group Box and Label, placed at the active cell. **Insert → ActiveX Controls…** adds the ten Forms 2.0 controls (Command Button, Check Box, Option Button, Toggle Button, Text Box, Combo Box, List Box, Label, Scroll Bar, Spin Button) in Design Mode, saved as Excel writes them (see Design Mode) |
| Controls | Properties (Format Control), Assign Macro | partial | New. Format Control sets the caption, cell link, input range, minimum, maximum and step; Assign Macro steps through the project's macros. Ctrl+click (Command+click) selects a control; Delete removes it. Controls cannot be moved or resized yet |
| Controls | Design Mode, View Code, Run Dialog | partial | New. ActiveX controls in a workbook are read from `xl/activeX/activeXN.xml`, their `.bin` (persistStreamInit or persistStream: the class id, then the MS-OFORMS control stream; persistStorage: the `contents` stream) or property bag, the sheet's `<controls>` entries and the VML shapes. Sheets draws the ten Forms 2.0 controls from their saved caption, value, colours and font; it never creates a native ActiveX or COM object, and other classes are drawn as a named box. Untouched controls keep every part byte for byte; an edited one rewrites only its properties, entries and VML anchor. **Design Mode** selects, moves (drag) and resizes (drag the bottom-right corner) controls. **Properties** edits (Name), Caption, Value, LinkedCell, ListFillRange, BackColor, ForeColor, Font, Size, Enabled and Visible, and checks each value as Excel does. Outside Design Mode a click operates the control: a CheckBox, OptionButton, ToggleButton, ScrollBar, SpinButton or ListBox writes its LinkedCell (undoable), and the linked cell drives the control. A click runs `Sheet1.CommandButton1_Click` (and Change events run) in the macro sandbox only when the workbook's macros are enabled under the Trust Center settings; otherwise nothing runs. **View Code** opens the sheet's module in the Visual Basic editor at the selected control's default event procedure, adding `Private Sub CommandButton1_Click()` when it is missing. VBA reads and sets `Sheet1.CommandButton1.Caption`, `.Value` and `OLEObjects("CheckBox1").Object.Value`. **Run Dialog** is partial: Excel 5 dialog sheets open as locked, empty sheets and are kept byte for byte, but Sheets cannot show or run them, so Run Dialog says so. Limits: `Me.` and unqualified control names in sheet modules, ComboBox typing, TextBox editing in the grid (type into the linked cell or set Value in Properties), Left, Top, Width and Height in Properties (drag in Design Mode; VBA reads them) and control events other than Click and Change are not supported. `scripts/verify-workbook.sh --activex` checks a Sheets workbook in desktop Excel; it has not been run yet |
| XML | Source, Map Properties, Import, Export, Refresh Data | partial | New. **Source** opens the XML Source pane with the map's element tree (repeating and required elements marked, and where each is mapped). **Add Map…** reads an XML Schema (.xsd), or makes one from a sample XML file the way Excel does when no schema is given. Select an element, then a cell, and choose **Map to**: a single element maps to that cell, a parent maps its children down the column, and a repeating element becomes an XML table with one column per child; a single element next to an XML table of the same list adds a column. **Import** reads an XML data file into the mapped cells and tables (overwrite or append); with no map it makes one from the file. **Export** writes the mapped data as XML in the map's element order, and refuses data that does not fit the schema when Validate is on. **Map Properties** sets the name, Validate, Save data source definition, Adjust column width, Preserve column filter, Preserve number formatting and Overwrite/Append. **Refresh Data** rereads the saved data source and asks **Allow** or **Deny** before reading a file you have not picked this session. Saved as `xl/xmlMaps.xml`, `xl/tables/tableSingleCellsN.xml` and `xmlColumnPr` in table columns; parts Sheets does not change keep their XML. Sheets never fetches a schema: schemas that import or include others, and XML with a DOCTYPE, are refused. Preserve column filter is saved for Excel only; lists of lists, mixed content and XML tables that move with inserted rows are not supported. `scripts/verify-workbook.sh --xml-maps` checks the result in desktop Excel. On 2 January 2027 Excel 16 (build 20729) first refused the file because its single mapped cells reused the table's id; Sheets now numbers them after the table ids, as Excel does, and Excel opened it, read the map, cells and column XPaths, exported and imported XML, and saved a copy Sheets read back |

## Context menu and Quick Access

| Command | Status | Notes |
|---|---|---|
| Cell context menu (Shift+F10) | yes | Cut, Copy, Paste, Paste Special, Insert, Delete, Hide, Clear, Format Cells, Sort, Filter |
| Row and column header menus | yes | |
| Sheet tab menu (Insert, Delete, Rename, Move, Hide, Tab Color) | partial | New. Right-click a tab for Insert Sheet, Rename, Move or Copy, Tab Color, Hide, Unhide, Select All Sheets and Ungroup Sheets (when sheets are grouped). Delete, View Code and Protect Sheet are not on it. Before it, rename, move and hide were only on **Home → Cells** |
| Quick Access Toolbar | yes | Customizable pins with key tips 1–9 |
| Collapse the Ribbon | yes | New. Ctrl+F1 (Command+Option+R on the Mac). A tab click shows its commands until the next cell click |
| Status bar modes (Extend Selection, Add to Selection, End Mode) | yes | New. F8, Shift+F8 and End, then an arrow. Escape or the same key ends the mode |
