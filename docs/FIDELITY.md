# Workbook fidelity: PivotTables, charts, conditional formats and references

This page lists what Sheets does with these parts of a workbook it did not
create, what is missing, and what has been checked against desktop Excel.
"Unverified" means the behavior has tests in Sheets but has not been run
against Excel. Run the listed probe with `./scripts/verify-workbook.sh` when
the Windows lab is available (see [tests/README.md](../tests/README.md)).

## Survey (January 2027)

Before this work, Sheets could already:

- Create its own PivotTables (`SheetsPivot*`) with nested row and column
  fields, Sum, Count, Average, Min and Max, date grouping, one linked slicer,
  Refresh and GETPIVOTDATA. These are verified in Excel
  (`--pivots`, `--date-groups`, `--slicers`).
- Keep every other PivotTable's parts byte for byte. Their saved cells showed,
  but GETPIVOTDATA returned `#REF!` and Refresh did nothing.
- Keep imported charts and edit titles, legends, series, sources, types,
  trendlines, labels, data tables and bounds, working from the original XML
  so unknown elements survive (many probes, see tests/README.md).
- Read conditional formats of type `cellIs` (greater than, less than, equal),
  `expression`, duplicates, unique, top/bottom, above/below average,
  two-color scales and data bars with min/max thresholds, and `3Arrows` icon
  sets. Other rules were kept in the file but not drawn.
- Evaluate 3-D references such as `Jan:Mar!A1:B3` in aggregate functions
  (verified, `--spans`), structured references with `#All`, `#Data`,
  `#Headers`, `#Totals` and `#This Row`, spilled ranges (`A1#`) and cached
  external workbook values (verified, `--external-cache`).

## Gap list and status

Highest value first. A checked box means implemented and tested in Sheets;
the Excel column says whether desktop Excel has confirmed it.

### PivotTables from other producers

| | Feature | Excel |
|---|---|---|
| [x] | Read pivotCacheDefinition, pivotCacheRecords and pivotTableDefinition (shared and inline items, worksheet and table sources) | Unverified |
| [x] | Render the report from the cache: row, column and filter fields, several value fields | Unverified |
| [x] | Sum, Count, Average, Max, Min, Product, Count Numbers, StdDev, StdDevp, Var, Varp | Unverified |
| [x] | Show values as % of grand total, % of row, % of column, running total, difference from, % of, % difference from, index | Unverified |
| [x] | Date groups (years, quarters, months, days, hours, minutes, seconds), number ranges, manual groups | Unverified |
| [x] | Subtotals at top or bottom, grand totals on or off, compact, outline and tabular layouts | Unverified |
| [x] | Hidden items, report filter selection, ascending and descending item order | Unverified |
| [x] | GETPIVOTDATA against imported reports, including subtotals and grand totals | Unverified |
| [x] | Refresh from the source range, with undo; Save writes new records and items and sets refresh on load | Unverified (`--native-pivots`) |
| [x] | Field list operations: move fields between rows, columns and filters, add, remove and change value fields, Show Values As and layout, with undo; Save rewrites the axes | Unverified |
| [x] | PivotTable Fields pane: field check boxes, drag or menu moves between Filters, Columns, Rows and Values, Move Up/Down, Value Field Settings (name, summary, Show Values As with base field and item, built-in number format), layout; one undo step each, including the saved definition | Unverified |
| [ ] | The pane shows three fields per area and four base fields; PivotTables Sheets made are shown read-only; custom number formats (id 164 and up) cannot be chosen | Not started |
| [ ] | Calculated fields and items, OLAP and Data Model caches, external sources | Left opaque |
| [ ] | Several subtotal functions per field, custom subtotal captions, "show items with no data" for grouped fields | Not started |
| [ ] | Report filter rows above the table are not redrawn on Refresh | Not started |
| [ ] | x14 show-values-as (% of parent row/column/total, rank) | Not started |

Known approximations (not yet compared with Excel): the header of a report
with no row fields, the caption cells in outline and tabular layouts with
several column fields, running totals in grand total cells (left blank) and
difference from a missing base item. Pivot cell styles, number formats other
than percentages, indentation and `sd` (show details) flags are not redrawn;
Excel reapplies its PivotTable style after refresh on load.

### Charts

| | Feature | Excel |
|---|---|---|
| [x] | Unedited charts, chartex parts and drawings pass through unchanged | Existing (byte-for-byte save test) |
| [x] | Edits splice the original chart XML so unknown elements and extensions survive | Verified (`--charts`, `--elements`, ...) |
| [x] | Whole-workbook test: a title and legend edit keeps `mc:AlternateContent`, c16r3 extensions, user shapes, chart styles and chartex parts | Tested in Sheets |
| [x] | Excel 2016 chart types (chartex): waterfall with set-as-total points and connector lines, histogram and Pareto (bin width, bin count, overflow and underflow, automatic bins, interval side), box and whisker (inclusive and exclusive quartiles, mean markers and mean line, outliers, inner points), treemap (squarified, overlapping or banner parent labels), sunburst and funnel are drawn from the chartex part and the live cells; Excel's hidden `_xlchart.v1.N` range names are resolved on import | Excel 16 opens and saves all seven and reports their types (`--chartex`, 2027-01-01); hidden Excel exposes no histogram bins or box quartiles over COM, so those are checked in Sheets only |
| [x] | Insert → Charts → Place on This Sheet (or Insert → Recommended Charts) creates those seven types with Excel's default layouts; saving writes a chartex part with chart style and color parts (`xl/charts/_rels/chartExN.xml.rels`), their content types, a chartEx drawing relationship and an `mc:AlternateContent` anchor with Excel's fallback shape; insert is one undo step | Verified in Excel 16 (`--chartex`, 2027-01-01): opens without repair, saves, and Sheets reads Excel's copy back |
| [x] | Chartex title, legend position, data labels and waterfall "Last Point Total" edits splice the original part; size and position edits rewrite only the anchor; unknown XML survives | Tested in Sheets |
| [ ] | Chartex: delete and duplicate of imported charts, axis titles, number formats, series colors and styles, map charts, editing bins or quartile method | Not started |
| [x] | Stock charts (High-Low-Close, Open-High-Low-Close with up-down bars, and both volume variants with prices on a second axis) and surface charts (3-D surface, wireframe, contour, wireframe contour) are drawn from the live cells; imported ones keep their XML and offer title and legend edits | Unverified (`--stock-surface`) |
| [x] | Insert → Charts → Place on This Sheet creates the eight stock and surface types as stockChart, barChart + stockChart, surface3DChart and surfaceChart parts | Unverified (`--stock-surface`) |
| [ ] | Stock and surface: changing the data range, series formatting, band colors and major unit, rotation, data labels; volume charts whose stock group comes before the bar group are not drawn | Not started |
| [x] | Combo charts with a secondary axis: Chart Design sets each series to column, line or area and to the primary or secondary axis (undoable); saved as one group per type and axis with a second catAx (hidden) and valAx (right, crosses at max); imported combos keep each series' type and axis and stay editable | Unverified (lab unavailable; `--combo-chart`) |
| [ ] | Combo limits: horizontal bars, stacked bars mixed with other types and 3-D groups cannot be combined; on charts with a secondary axis the axis titles, bounds and gridlines cannot be edited; Sheets' own report Combo (Insert → Combo) still uses one value axis | Not started |

The combo preview draws both value ranges from zero with their limits as
text beside the plot, not Excel's rounded axis steps, and ignores stacking.
Regrouping writes series in group order, so after reopening the series
list follows the groups (columns, areas, lines) rather than the original
order. The `--combo-chart` probe has not run because the lab Excel was
unavailable.

The stock and surface previews are approximations: surface bands use
rounded axis steps and the Office palette rather than the chart style's
band colors, contours are drawn from a bilinear grid in up to six
subdivisions per cell rather than Excel's contour lines, blank surface
cells count as zero, the 3-D view uses a fixed oblique projection rather
than the chart's rotation and perspective, and surfaces show at most 30
categories and 15 series.

Chartex previews use documented rules that have not been compared with
Excel yet: automatic bins use Scott's rule (3.5 × sample standard
deviation / n^(1/3)) starting at the minimum; quartiles follow
QUARTILE.INC and QUARTILE.EXC; whiskers stop at 1.5 × IQR; the treemap is
the squarified layout of Bruls et al. with the largest item first, which is
close to Excel's but not checked rectangle by rectangle; sunburst segments
run clockwise from twelve o'clock, largest first; blank parent cells in a
hierarchy repeat the label above. Bin labels show three decimals. The bin
edge tests check Scott's rule on known datasets against values computed
outside Sheets, not against Excel. New chartex parts link a chart style
part (every entry the schema requires, theme colors, not a copy of one of
Excel's numbered styles) and Excel's default color cycle, and the funnel
anchor requires `cx2` while the others require `cx1`; whether Excel opens them
without repair is what `./scripts/verify-workbook.sh --chartex` checks
(it also compares bin edges and quartiles). The lab was unavailable, so it
has not run.

### Threaded comments

| | Feature | Excel |
|---|---|---|
| [x] | `xl/threadedComments/threadedCommentN.xml` (worksheet relationship `…/2017/10/relationships/threadedComment`) and `xl/persons/person.xml` (workbook relationship `…/relationships/person`) are read: `ref`, `id`, `dT`, `personId`, `parentId` replies, `done` and `text`; people keep displayName, userId and providerId | Unverified |
| [x] | The legacy note Excel writes beside each thread (author `tc={id}`, "[Threaded comment] Your version of Excel allows you to read this threaded comment…") and its VML shape are kept for older Excel and not shown as a note; a placeholder without a thread shows as a note | Unverified |
| [x] | An unrelated edit keeps both parts byte for byte. A thread edit rewrites the comment list in cell order from each comment's original element, changing only `ref`, `done` and, for an edited text, `text` (dropping its now stale `mentions`); unknown attributes, mentions and extLst survive, and person.xml only gains new people | Tested in Sheets |
| [x] | New threads write the threaded part with its Override content type (`application/vnd.ms-excel.threadedcomments+xml`) and relationship, person.xml (`application/vnd.ms-excel.person+xml`) with a generated GUID `userId` and providerId `None`, and the legacy placeholder note and VML shape with the reply text, as Excel does | Unverified: Excel has not opened these files yet |
| [x] | Threads, their placeholders and VML shapes move with row and column inserts and deletes and with sort (notes now move with sort too), and every change undoes | Tested in Sheets |
| [ ] | `mentions` are kept but not shown or created; a cell with both a note and a thread, `xr:uid` on new placeholders, and threads in cut and paste or copied sheets | Not started |

### Pictures, shapes and text boxes

| | Feature | Excel |
|---|---|---|
| [x] | Pictures (`xdr:pic` with an image relationship to `xl/media`), shapes and connectors (`xdr:sp`, `xdr:cxnSp`) in two-cell, one-cell and absolute anchors are read and drawn at their anchor, scrolling and zooming with the sheet | Unverified |
| [x] | Preset geometry drawn: rect, roundRect, ellipse, line and straightConnector1 (with a tail arrowhead), rightArrow; other presets and custom geometry are drawn as their bounding rectangle | Unverified |
| [x] | Plain `srgbClr` fills and outlines, `noFill`, flips on lines, text box (`txBox`) and text body paragraphs are read; theme colors use the Office defaults | Unverified |
| [x] | Move, resize and text edits splice only the anchor's from/to (or ext and pos), the object's `a:xfrm` extent and the text paragraphs; the first run's formatting, `bodyPr`, `lstStyle`, extLst and every other anchor stay byte for byte | Tested in Sheets |
| [x] | Groups in groups, charts, groups holding charts, ink, `mc:AlternateContent` and objects whose cNvPr id is shared are not loaded and stay in the file untouched; objects with noMove, noResize or noSelect locks are drawn but cannot be moved, resized or deleted | Tested in Sheets |
| [x] | Groups (`xdr:grpSp`) load with their pic, sp and cxnSp children placed through the grpSpPr `chOff` and `chExt`, draw their members and move and size as one; a move rewrites only the anchor and the group's own `a:ext`, so the children stay byte for byte. Group writes a new grpSp whose child space is its own EMU box and removes the members' old anchors; Ungroup writes the members as new anchors | Tested in Sheets |
| [x] | Z-order is the anchor order: Bring Forward, Send Backward, Bring to Front and Send to Back reorder the objects, and the save moves the anchors of loaded and new objects into that order in the slots they held, leaving charts and unloaded anchors in place | Tested in Sheets |
| [x] | `a:xfrm` rot, flipH and flipV are read on objects and groups and written by Rotate and Flip (a flip of a turned object mirrors its angle); cNvPr hidden and name are read and written by the Selection Pane | Tested in Sheets |
| [x] | Insert → Pictures, Shapes and Text Box write a new two-cell anchor, a new `xl/media` part with a Default content type and a drawing relationship; Delete removes only that object's anchor and keeps the media part | Tested in Sheets |
| [x] | Inserting or deleting rows and columns follows the placement: Move and size with cells (`editAs="twoCell"` or no editAs) moves both corners with their cells, and deleting every line an object covers leaves it zero high or wide; Move but don't size (`oneCell` and one-cell anchors) moves the top-left corner and keeps the EMU size; Don't move or size (`absolute` and absolute anchors) keeps the EMU position. The objects change in the same undo step as the cells. Insert or Delete Cells with a shift leaves objects where they are | Unverified |
| [x] | Resizing or hiding rows and columns (filters too) sizes only move-and-size objects; the others keep their EMU size and position, and the save rewrites their far corner | Unverified |
| [x] | Charts take part in the same row and column edits with their editAs placement; a chart keeps at least one row and column, and a Move but don't size chart keeps its line count rather than its EMU size | Unverified |
| [x] | Move or Copy (Create a copy) copies pictures, shapes and text boxes; the save writes a new drawing part for the copy, new `xl/media` parts and new relationships. Worksheet.Copy in VBA does the same | Tested in Sheets |
| [x] | Moving and resizing keep EMU offsets inside cells, as in Excel; hold Alt (Option on Mac) to snap the dragged edges to gridlines | Tested in Sheets |
| [x] | Cut, Copy and Paste of the selected object, within a sheet and between sheets: the object is pasted at the active cell with its EMU size and placement; a picture gets a new media part. Copying cells forgets the copied object | Tested in Sheets |
| [x] | VBA `Shapes` (Count, Item by index or name, AddShape, AddTextbox, Left, Top, Width, Height, Name, Type, Delete, `TextFrame2.TextRange.Text`, `TextFrame.Characters.Text`, ZOrder, ZOrderPosition, Rotation, IncrementRotation, Flip, Visible, `Shapes.Range(...)` with Count, Item, Group, Ungroup and ZOrder, and `Shape.Ungroup`); see [VBA.md](VBA.md) | Tested in Sheets |
| [ ] | Drawing turned groups and turned text glyphs, pictures at angles other than quarter turns, groups in groups, effects, gradients, pictures from a URL, cropping, alt text editing, charts in the z-order, charts on copied sheets, copying and pasting charts, and keeping an object's unknown XML when it is copied (copies are rebuilt from the fields Sheets reads, so text formatting beyond the first run's color is dropped) | Not started |

### Form controls

| | Feature | Excel |
|---|---|---|
| [x] | Buttons, check boxes, option buttons, combo (drop-down) boxes, list boxes, spinners, scroll bars, group boxes and labels are read from the legacy VML drawing (`x:ClientData` ObjectType, `x:Anchor`, `x:FmlaMacro`, `x:FmlaLink`, `x:FmlaRange`, `x:Checked`, `x:Val`, `x:Min`, `x:Max`, `x:Inc`, `x:Page`, `x:Sel`, `x:DropLines`) and from `xl/ctrlProps/ctrlPropN.xml` with the worksheet's `<control>` names and `controlPr` macros; ctrlProps wins where the two disagree. Unreadable control markup leaves the controls undrawn and the parts untouched | Unverified |
| [x] | Controls are drawn at their anchors in the flat Windows style: a button with its caption, a check box (checked, cleared or mixed), an option button, a combo box with its arrow and selected item, a list box, spinner arrows, a scroll bar with its thumb and a group box frame with its caption | Unverified |
| [x] | A click operates the control and writes its linked cell (`TRUE`/`FALSE`, `#N/A` for mixed, the option's position in its group, the selected item or the value), then recalculates; a linked cell typed or calculated drives the control, as in Excel. Option buttons are grouped by the smallest group box that holds their top-left corner. Each click is one undo step with its cell | Tested in Sheets |
| [x] | A button's (or any control's) assigned macro runs through the ordinary macro path: the Trust Center setting applies, a workbook whose content is not enabled asks first, and Application.Caller returns the control's name | Tested in Sheets |
| [x] | Developer → Insert adds a Button, Check Box, Option Button, Combo Box, List Box, Spin Button, Scroll Bar, Group Box or Label at the active cell and opens Format Control (caption, cell link, input range, minimum, maximum, step and Assign Macro, which steps through the project's macros); Ctrl+click (Command+click on the Mac) selects a control for Format Control and Delete. Every change undoes | Tested in Sheets |
| [x] | Saving writes new controls as Excel 2010 and later does: a VML shape (`_x0000_t201`), a ctrlProps part with its Override content type and relationship, and a `<control>` entry with `controlPr` and its anchor inside `mc:AlternateContent Requires="x14"`. An edited control rewrites only its `x:ClientData` values, caption and ctrlProps attributes; a deleted one drops its VML shape and `<control>` entry. Sheets whose controls did not change keep every part byte for byte | Unverified: Excel has not opened these files yet |
| [ ] | Moving and resizing controls, dragging a scroll bar's thumb, scrolling a long list box, multi-select list boxes, edit boxes and dialog sheets, ActiveX controls (kept untouched), Design Mode, and copying controls with Move or Copy | Not started |

### Page headers, views and backgrounds

| | Feature | Excel |
|---|---|---|
| [x] | `<headerFooter>` with oddHeader, oddFooter, evenHeader, evenFooter, firstHeader and firstFooter and the differentFirst, differentOddEven, scaleWithDoc and alignWithMargins flags is read and written; copies inside `customSheetViews` are left alone. An unedited sheet saves byte for byte | Tested in Sheets |
| [x] | Header codes: `&L`, `&C`, `&R` sections (text before the first goes to the centre), `&P` (with `&P+n`), `&N`, `&D`, `&T`, `&F`, `&A`, `&Z`, `&&`, `&"font,style"`, font size, `&B`, `&I`, `&U`, `&E`, `&S` and `&KRRGGBB` | Tested in Sheets |
| [x] | Print preview puts headers and footers in CSS page margin boxes with `counter(page)` and `counter(pages)`, with `:first` and `:left` pages for the first-page and even-page versions | Tested in Sheets |
| [ ] | Header pictures (`&G`, `legacyDrawingHF`), theme colours (`&K01+000`), mixed fonts in one section on the printed page, and page counts that restart for each sheet of a workbook print | Not started |
| [x] | The first `sheetView`'s `view="pageLayout"` is read and written; other view values are kept | Tested in Sheets |
| [x] | `customWorkbookViews` (name, GUID, active sheet, includePrintSettings, includeHiddenRowCol) and each sheet's `customSheetView` (scale, view, selection, pageMargins, printOptions, pageSetup, headerFooter) are read; new views are written with the same elements, and imported views are written back unchanged | Tested in Sheets |
| [x] | Hidden rows and columns of a view are the hidden `Z_<GUID>_.wvu.Rows` and `.wvu.Cols` defined names; they stay out of the Name Manager and are removed with their view | Tested in Sheets |
| [ ] | Custom view filter settings (`autoFilter` in the view, `.wvu.FilterData`), print areas and titles in views, hidden sheets and window size | Kept in imported views, not applied |
| [x] | Sheet background: the worksheet `<picture r:id>` and its image relationship are read; Background writes a new media part and relationship, Delete Background removes the element and the relationship | Tested in Sheets |

None of the headers, custom views and backgrounds Sheets writes has been
opened in desktop Excel yet.

### PDF export

| | Feature | Excel |
|---|---|---|
| [x] | File → Export → PDF and Save as PDF write PDF 1.4 with a valid cross-reference table, one page per printed page, for the active sheet, the entire workbook (visible sheets) or the selection | Tested in Sheets |
| [x] | Pagination matches Print: print areas, print titles repeated on every page, manual breaks, automatic breaks by row height and column width, pages down then over, Scale to Fit (manual breaks ignored, as in Excel) and scale percentages, orientation (Auto turns sheets of seven or more columns), Letter, A4 and Legal paper, and Normal, Narrow, Wide and custom margins. Pages with nothing on them are left out. Without a print area the used range grows to cover charts and shapes | Tested in Sheets |
| [x] | Headers and footers in the margins at 0.3 inches (0.5 with Wide margins) with `&P`, `&N`, first-page and even-page versions, fonts by name (Times, Courier, else Helvetica), bold, italic, size and `&K` colours; page numbers run through a workbook export | Tested in Sheets |
| [x] | Cells: displayed values, fills, conditional formatting fills, fonts and data bars, bold, italic, underline, strike, colours, horizontal and vertical alignment, indent, wrap text, merged cells, borders (double as two lines), gridlines and row and column headings. Text uses the standard 14 fonts with AFM widths; left-aligned text runs on over empty cells | Tested in Sheets |
| [x] | Pictures and IMAGE results are image XObjects (JPEG passed through as DCTDecode, other formats decoded and stored with Flate and an alpha soft mask); rectangles, ellipses, lines and text boxes are vector shapes | Tested in Sheets |
| [x] | Charts are vector paths from the same data sample the grid previews: columns, bars, lines, areas, pies, doughnuts, scatter and bubble points, with a title, value axis and legend. Charts without a sample (Excel 2016 chart types, stock and surface charts) print as a framed title | Tested in Sheets |
| [ ] | Characters outside Windows-1252 (printed as `?`; no embedded fonts), Calibri and other fonts (printed as Helvetica), rotated text and objects, groups, conditional formatting icons, sparklines, the sheet background, print quality, first page number, Center on page, comments at end of sheet, black and white and draft, and Excel's exact chart styling | Not started |

No PDF from Sheets has been compared with one Excel exports from the same
workbook yet.


Column widths in Sheets are in pixels with a wider default than Excel, so a
one-cell or absolute anchor keeps its size in EMU but can land over
different cells than in Excel. The line-shift rules follow Excel's
documented placement options and have not been compared with desktop Excel
yet. None of this has been opened in desktop Excel yet.

### Forecast sheets

| | Feature | Excel |
|---|---|---|
| [x] | Data → Forecast Sheet writes Excel's table layout: Timeline and Values headers from the source header row (or Timeline and Values), `Forecast(Sales)`, `Lower Confidence Bound(Sales)` and `Upper Confidence Bound(Sales)`; the last actual value is repeated in the three forecast columns so the lines join | From Microsoft's documentation and published examples; not yet compared with a sheet Excel made |
| [x] | Formulas `=FORECAST.ETS(A14,$B$2:$B$13,$A$2:$A$13,1,1)`, `=C14-FORECAST.ETS.CONFINT(A14,$B$2:$B$13,$A$2:$A$13,0.95,1,1)` and `=C14+…`: seasonality (1 for automatic), data completion (1 interpolate, 0 zeros), and aggregation only when it is not Average | Unverified |
| [x] | Forecast timeline steps: the history's smallest gap, or whole months when every date is a whole number of months apart on the same day | Unverified |
| [x] | Statistics table in G1:H8 (`Statistic`, `Value`, Alpha, Beta, Gamma, MASE, SMAPE, MAE, RMSE with `FORECAST.ETS.STAT`) and a line chart of the four columns; the table is Table1 with TableStyleMedium2 | Placement unverified; Excel's chart styling (dashed bounds, orange forecast) is not copied |
| [ ] | Column chart, Forecast Start before the last point, the dialog's live chart preview, the Options section collapsing | Not started |

The timeline and values are copied as values sorted by time, and rows with
a blank value are kept blank. The tests use twelve months of sales from
`forecast_sample` in `src/forecast_sheet.blood`.

### Timelines

| | Feature | Excel |
|---|---|---|
| [x] | Read timeline caches (`timelineCacheDefinition`: name, source field, selection and bounds) through workbook relationships of type `2011/relationships/timelineCache`, and timelines (`xl/timelines`, level and caption) through worksheet relationships | Tested in Sheets with hand-written parts |
| [x] | Untouched timeline parts, their x15 workbook and worksheet extensions and the pivot cache extensions are kept byte for byte | Tested in Sheets |
| [x] | A changed level rewrites `level` and `selectionLevel`; a changed range rewrites `<selection startDate endDate>` and `filterType` (`dateBetween`, or `unknown` with no selection) in the cache | Unverified: Excel may also expect the PivotTable's own date filter to change |
| [x] | On a PivotTable Sheets made, a timeline filters the source rows by the selected days before the report is rebuilt, in one undo step with the selection | Tested in Sheets |
| [ ] | Writing a new timeline (timeline, cache, drawing anchor, x15 extensions, `NativeTimeline_` name); refiltering an imported PivotTable; several timelines on one sheet; dragging a range on the timeline; timeline styles and the Timeline tab | Not started |


Imported rules the editable rule list cannot hold are now drawn read-only
from their original XML, which Sheets never rewrites. They take part in
priority order and Stop If True together with editable rules. Moving cells
across main-namespace rules Sheets cannot edit stays blocked, as before.

Excel 2010 rules in the worksheet extension (`<x14:conditionalFormatting>`,
used for data bars, x14-only icon sets such as 3 Stars, and cross-sheet rule
formulas) used to be missed when Sheets read the sheet: it looked for the
prefixed element name, which the XML reader never reports, and then read the
block as a main-namespace rule with no range, so every cell move on the sheet
was refused. Sheets now reads each block's `xm:sqref` and `xm:f` values and
moves them the way it moves ordinary rules. Insert and delete rows or
columns, Cut and Paste, and Insert or Delete Cells shift the range and the
formulas, with one Undo step. Saving rewrites only those values and removes
a block whose cells were all deleted. Sorting leaves the ranges where they
are, as in Excel. A part of a range that moves becomes a second area of the
same rule (for example `A2:A4 G1:G2`); that is how Excel fragments ranges
too, but this case has not been compared with Excel. Moving x14 rule cells
to another sheet, splitting the first area of a rule whose formulas use
relative references, and blocks whose range Sheets cannot read still block
the move. Row and column edits still leave the ranges of unsupported
main-namespace rules unchanged.

| | Feature | Excel |
|---|---|---|
| [x] | Cell value greater/less/equal, formula, duplicates, unique, top/bottom, above/below average, stop if true, priority | Existing, see README |
| [x] | Between, not between, not equal, greater or equal, less or equal, text comparisons | Unverified (`--rule-imports` covers between) |
| [x] | Text contains, does not contain, begins with, ends with (Excel's saved formula is evaluated) | Unverified (`--rule-imports` covers contains) |
| [x] | Dates occurring, blanks, no blanks, errors, no errors (saved formula) | Unverified |
| [x] | Above/below average by standard deviations, rules over several ranges | Unverified |
| [x] | Two- and three-color scales with min, max, number, percent, percentile and formula thresholds | Unverified (`--rule-imports` covers percentile) |
| [x] | Data bars with thresholds, lengths, negative fill color and automatic or middle axis from the x14 extension | Unverified |
| [x] | Icon sets (all 3, 4 and 5 icon sets), `gte`, reverse, show icon only, custom x14 icons | Unverified |
| [x] | x14 conditional formats and unsupported rules round trip unchanged | Unverified in Excel, tested in Sheets |
| [x] | x14 rule ranges and formulas follow row and column inserts and deletes, Cut and Paste and Insert/Delete Cells; saved and reopened | Unverified |
| [x] | Differential font color, bold, italic, underline, strikethrough, borders and number format, imported and set in Rule Colors | Unverified (`--rule-imports` covers a font-only dxf; lab unavailable) |
| [x] | Editing imported rules in Manage Rules (settings text, Stop If True, Apply Colors), undoable, saved by patching the original XML | Unverified (`--rule-edits`; lab unavailable) |

A rule's differential style is drawn property by property: the first
rule by priority that sets a property (fill, font color, bold, italic,
underline, strikethrough, borders, number format) wins it, and later rules
may still set the others. A dxf with no fill no longer paints the default
pink. RGB, theme (with tint) and indexed colors are read. Borders draw with one color and the dxf weight; dashed styles
draw solid. Print preview and the backstage thumbnail still use the fill
only. Rule Colors sets font color, Bold, Italic, Underline, Strike, a thin
border on all sides and a number format for new rules and for Apply
Colors.

Manage Rules lists imported rules after the editable ones (Next and
Previous step through both). An imported rule shows its settings as
`key=value` pairs separated by `;`, for example
`type=cellIs; op=between; f=2 | 4; stop=0`. Keys: `type` (within its
family: text rules, blank and error rules, duplicate and unique), `op`
(cell value operators and date periods), `f` (formulas, `|` between them),
`text`, `rank`/`percent`/`bottom`, `below`/`equal`/`stddev`, `cfvo`
(`kind:value`, `:gt` for a strict threshold), `colors`, `min`/`max`/`axis`/
`negative`/`samenegative`/`rtl` for data bars, `icons`/`reverse`/`custom`
(`set:id`) and `iconly`, and `stop`. Text, blank, error and date rules get
the formula Excel writes for them. Apply Settings is one Undo step. Saving
patches only those attributes and children in the rule's XML, so x14 ids,
inline x14 differential styles, border and axis colors and unknown
attributes stay; a data bar's x14 twin gets the Excel 2010 settings.
Apply Colors (fill and Rule Colors font, border and number format) works on
main-namespace rules; x14-only rules keep their inline dxf. Ranges and
priorities of imported rules cannot be edited, and cell moves over an
edited x14 rule redraw it from the file's formulas until saved.

Icons are drawn as text glyphs in Excel's colors, not Excel's bitmaps. The
standard deviation rule uses the population standard deviation; Excel's
choice has not been measured.

### Advanced references

| | Feature | Excel |
|---|---|---|
| [x] | 3-D references in aggregate functions | Verified (`--spans`) |
| [x] | Quoted, one-cell and named sheet spans in SUMIF, COUNTIF, AVERAGEIF and the *IFS functions return `#VALUE!` like the unquoted form (they returned `#REF!`) | Unverified for these forms |
| [x] | Structured references with special items and `#This Row` | Existing (`structured.tsv`, `--table-lines`) |
| [x] | Spilled range references (`A1#`, ANCHORARRAY) | Existing (`--trim` covers saved spills) |
| [x] | External workbook references read from the saved cache | Verified (`--external-cache`) |

### Workbook theme

| | Feature | Excel |
|---|---|---|
| [x] | The theme part's 12 colour slots and its major and minor Latin fonts are read; a workbook without one uses the Office (2023+) theme | Palettes copied from Excel's built-in theme files |
| [x] | Theme colours with tints in cell fonts and solid fills resolve with Excel's tint rule (whole-number HLS, 240 steps) | Verified: all 616 colours desktop Excel reported for 28 base colours and 22 tints match (`theme_tint` tests) |
| [x] | Cells keep their theme reference: a theme change recolours them, and edited cells save `theme` and `tint` again | Tested in Sheets |
| [x] | A changed theme saves by replacing only the colour scheme and the two Latin typefaces in the theme part; new workbooks get a theme part | Tested in Sheets |
| [x] | Page Layout → Themes applies a whole theme (Office, Office 2013 - 2022, Office 2007 - 2010, Facet, Badge, Berlin, Vapor Trail): colours, heading and body fonts, the effect scheme (`a:fmtScheme`), the `a:theme` name and the `thm15:themeFamily` extension, in one undo step. Effects switches the effect scheme alone among Office, Office 2013 - 2022 and Office 2007 - 2010. The effect scheme is read, named when it matches a built-in one, and kept on save | Values copied from theme parts Office wrote: the Office effect schemes from Excel 2007, 2013 - 2022 and 365 workbooks, each matched by a second copy; Facet, Badge, Berlin and Vapor Trail from Office's theme files, their colours also matched against a published table of Excel's themes. Tested in Sheets; `--themes` (desktop Excel) has not been run yet |
| [x] | Fonts with a theme scheme (`<scheme val="minor"/>` or `major`) in styles.xml are renamed to the theme's fonts on save, as Excel does, so other readers show them; dxf fonts are left as they are | Tested in Sheets |
| [x] | Border colours are kept per edge (`rgb`, `theme` with `tint`, `indexed`, automatic), drawn, recoloured by a theme change and saved back; untouched edges keep their XML. Home → Borders → Line Color (Automatic, standard, theme grid, #RRGGBB) sets the pen for the next borders, as in Excel. VBA `Borders(...).Color`, `ColorIndex`, `ThemeColor` and `TintAndShade` read and write them | Tested in Sheets (`theme_color_checks`) |
| [x] | Theme and indexed colours with tints in conditional format dxfs (fill, font, border), colour scales and data bars, sparklines and sheet tab colours; dxf fonts and borders, sparklines and tabs save their theme references, and a theme change recolours dxf fills and fonts, sparklines and tabs | Tested in Sheets |
| [x] | Chart series `a:schemeClr` fills and lines with `lumMod`, `lumOff`, `satMod`, `tint` and `shade` resolve with DrawingML's rules and follow a theme change until the series colour is edited | lumMod/lumOff: matches Office's theme grid for Accent 1 of Office 2013 - 2022 (DAE3F3, B4C7E7, 8FAADC, 2F5597, 203864); tint and shade unverified |
| [x] | Indexed colours use the legacy 64-colour palette, or the workbook's `<colors><indexedColors>`, which is kept on save; 64 is automatic | Palette from ECMA-376 §18.8.27; tested in Sheets |
| [ ] | Theme colours in shapes, text boxes, chart titles, axes, data points and chartex parts; gradient fills | Not started |
| [ ] | Theme fonts change the grid's font (the grid draws Arial, Times New Roman, Courier New or its own font) | Not started |

Text 1 with no tint is read as the automatic text colour, since every
built-in palette makes it black.

Cell colours and DrawingML colours lighten and darken differently. A cell
`tint` steps luminance in Excel's whole-number 240-level HLS, so Accent 1
Lighter 40% of the 2013 - 2022 palette is 8EA9DB in a cell. A chart's
`lumMod='60000' lumOff='40000'` multiplies and offsets a fractional HSL
luminance and rounds once at the end, giving 8FAADC, the colour PowerPoint
and Excel charts show. DrawingML `tint` and `shade` mix with white or black
in linear light (sRGB companding), which no Office colour has been checked
against. Automatic border edges draw black, as in Excel. Borders drawn in
Sheets before a Line Color is chosen keep the grey-blue (465466) Sheets has
always used; an edge Sheets writes without a colour of its own saves as
`indexed='64'`, as Excel writes automatic. A sheet's Line Color pen is not
saved. A rule edited in Manage Rules or Rule Colors writes plain rgb for the
colours it sets, and a colour scale or data bar saved after an edit loses
its theme reference. Tints are saved as the shortest decimal
that reads back as the same number, so a tint Excel wrote as
`0.39997558519241921` is saved as `0.3999755851924192` when a cell is edited.
