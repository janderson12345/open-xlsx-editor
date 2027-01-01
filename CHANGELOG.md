# Changelog

## Unreleased

- **Fix:** Alt+Down on a table's heading opens that table's filter, as in Excel. It opened only the sheet's AutoFilter
  and moved down a cell on a table, whose filter buttons could be reached only with the mouse.
- **Screen readers (a second NVDA run in Edge)**: a heading with a filter says so, and whether it is filtering; a chart
  picked with Ctrl+Alt+5 says its kind, title and alt text, a picture or shape its kind and alt text; moved with the
  arrow keys, the cell it is now at. What was heard: docs/ACCESSIBILITY.md.

## 0.9.5

- **Fix:** `select()` called by the page while a cell was being edited put the text being typed into the newly selected
  cell, over what was there. The edit is now entered in its own cell first, as a click elsewhere does; `select()`
  returns false, and the selection stays, when that entry is refused.
- **Screen readers (an NVDA run in Edge)**: Ctrl+B, I, U and 5 say "Bold on" or "Bold
  off", and Delete "Cleared H2"; the active cell is no longer read in the
  middle of the ribbon's tabs. The ribbon keeps one height on every tab, as Excel's, so the sheet no longer moves.
- **Accessibility checks to match open-docx-editor's**: every control outside the grid at least 24px (the split
  buttons' arrows and the Name Box's arrow were 16 and 18px wide, and the formula bar 23px high in Linux's fonts),
  field borders at 3:1 (the ribbon's lists, the Name Box and the formula bar were 1.5:1), checked on every run with
  icon contrast, 200% and 400% zoom, WCAG's text spacing, label in name and the live region (test/a11y-more.mjs). A
  conformance draft by WCAG criterion with the evidence for each row: docs/ACCESSIBILITY.md.
- **PDF text in a font twin drawn, not blank**: text in an open-metric-fonts twin (a Microsoft font the computer
  lacks, with `fonts: { omf }`) came out blank in exported PDFs: there to copy and search, but nothing on the page.
  pdf-lib can't subset a WOFF2 file's outlines, so each twin file is now rebuilt as a TrueType font before it is
  embedded. Found by open-pptx-editor; the check renders the font the PDF holds, which the old test didn't.
- **open-metric-fonts 1.3.0**: 18 more Microsoft families drawn in metric-compatible open fonts where the computer
  lacks them (183 in all), the lighter, heavier and condensed styles of Georgia Pro, Verdana Pro, Gill Sans Nova,
  Rockwell and Rockwell Nova, Walbaum Display, Amasis MT Pro, Daytona and Trade Gothic Next; stray spikes on some
  letters of the bold and light styles are gone. The 165 families before keep every line metric and, by its release
  notes, every letter width. Hosts serving their own copy (`fonts.omf`) should update it to 1.3.0 (README, Fonts).
- **Chart category labels where Excel puts them**: next to the category axis line, which crosses at 0, so a chart
  with values below zero has its names on the $0 line inside the plot, as Excel draws it, not under the lowest value;
  Low and High (`tickLblPos`) put them below or above the plot, and a category axis crossing elsewhere (`crossesAt`)
  moves the line, the labels and the columns' feet. Measured against Excel's PDF of 8 charts.
- **Chart legends**: a legend's entries are spaced by their text's width as drawn, so a name in capitals no longer
  runs over the next entry's colour square (PROJECTED over ACTUAL in jsreport's dashboard, OPEN ISSUES over
  REVISIONS); they sit as in Excel's picture of the chart.

## 0.9.4

- **Save for a host**: `onSaveFile(bytes, fileName)` gives an app that loaded the workbook from somewhere (a server,
  a database, a jsreport asset) a Save to write it back there, apart from Save As (`onSave`), which stays a copy. A
  Save button before the ribbon's tabs, where Excel's Quick Access Toolbar has it, and Ctrl+S (Cmd+S) call it; it may
  return a promise, the workbook marked saved when it resolves and the message shown when it rejects; one save at a
  time. `dirty`, `markSaved()`, `saving` and `requestSave()` on the editor; `features: { save: false }` turns it off.
  Without `onSaveFile` nothing changes: no button, and Ctrl+S is the browser's. Asked for by jsreport-open-editors;
  the same API as open-docx-editor's.
- **Charts drawn from defined names**: a series given by a defined name (`[0]!Sales`), an OFFSET and COUNTA that grows
  with its table as a report writer leaves it, is drawn from the cells the name stands for, as Excel draws it, not
  from the cache the file kept. jsreport's Excel dashboard example now draws its 16 projects, as Excel does, not the
  template's 14 old ones.
- **Formulas written with = in front** (`<f>=SUM(G4:G19)</f>`, as jsreport's html-to-xlsx writes its totals) are read
  as Excel reads them and worked out; they had been left without a value.
- **Chart axes**: a value axis linked to its source shows the first cell's number format (dates as dd/mm/yyyy,
  \$#,##0), was General; categories in reverse order run top to bottom with the value axis above, as Excel draws a
  Gantt chart; an axis's own major unit with automatic ends goes out to whole units of it (-$500,000 to $1,250,000
  by $250,000, as Excel's); crowded category labels are turned 45 degrees; series are kept inside the plot area.

## 0.9.3

- **Save As can be turned off**: `features: { saveAs: false }` (or `setFeatures()`) stops F12 opening the Save As
  box, and leaves the key to the browser. A read-only editor with no `onSave`, a viewer, has it off already, as it
  has nothing of the user's own to save; `saveAs: true` turns it back on. The host's own `saveAs()` call still works.
- **Selected ranges drawn as Excel draws them**: a range of more than one cell is shaded with one outline round it,
  and the active cell inside it is left unshaded, without the separate box it used to keep. Ranges picked with Ctrl
  are each shaded with a thin edge, and the active cell is unshaded with a thin outline.

## 0.9.2

- **open-metric-fonts 1.2.0**: 14 more Microsoft families drawn in metric-compatible open fonts where the computer
  lacks them (165 in all): Calibri Light (the heading font of Excel 2013 to 2022's theme, named in 2,287 of 3,778
  customer workbooks), Wingdings (its check marks and symbols rather than the letters they're typed as; 121), Segoe
  UI and its Light, Semilight, Semibold and Black weights (98), Consolas (50), Arial Black, Symbol, Segoe UI Symbol,
  Wingdings 2 and 3 and Webdings. The 151 families before keep every width and line metric. Hosts serving their own
  copy (`fonts.omf`) should update it to 1.2.0 (README, Fonts).
- **Ready signals**: `whenSettled()` resolves once the editor has settled (no open waiting on the Password box, no
  font the sheet asked for still loading, the grid drawn), and the editor's element gets an `oxe-settled` event each
  time it settles after opening a workbook or a font arriving.
- **PDF export right after opening**: it waits for the fonts the print pages ask for and lays the pages out again
  once they've loaded, so a twin served late can't leave the pages measured in the fallback font and the rows at
  their old heights. (It had come out right in practice, as the export fetches each twin itself first.)
- **Ribbon buttons' names match what they show** (WCAG 2.5.3, label in name): glyphs such as A, ƒx and θ are drawn
  by CSS rather than as text in the button, and a button's name starts with the label it shows when its title
  doesn't say it word for word (Quick Styles, Style). The accessibility test now runs this rule on every ribbon tab.
- **Dependencies**: development tools updated within their ranges, cross-spawn among them for its advisory (not in
  the published package); Playwright 1.65.2, axe-core 4.14.1.

## 0.9.1

- **Security:** a workbook whose font is named constructor, __proto__ or another of JavaScript's own object
  property names opens: the font tables were looked up by the name as it stood, and the lookup threw, so the
  workbook didn't open (in 0.9.0 and before too). Such a font is now one Windows hasn't.
- **Security:** wrapped text that a crafted file makes very long is laid out at once. A word too wide for its column
  was cut a character at a time, measuring the line again for each, and the spaces after it walked over again at
  each cut: a cell of a million characters, a few KB zipped, took minutes, and a rich text of 300,000 runs
  overflowed the stack. Lines are now found by doubling and halving, Excel's widths summed once, and no more than
  the 32,767 characters a cell holds in Excel is measured. Line breaks are as before (checked on 6,000 texts).
- **Fix:** rows of wrapped text break their lines where Excel does. Lines are measured in the whole-pixel character
  widths Windows gives Excel, with Excel's own margin (7px for a short line in Calibri 11, a pixel more for every
  28px of text past 84), a hyphen is a place to break, and the spaces or hyphen a line ends with don't count toward
  its width. Under 8pt text is measured in Small Fonts, as Excel draws it; italics have their own widths; rich text
  is measured run by run, each line as tall as its tallest run. Measured in Excel itself at every column width.
- **Fix:** rows are the pixel taller that Excel makes them for text in a font smaller than the workbook's own. Excel
  sets all bottom-aligned text of a row on one baseline, so a cell takes its lines and what the row's deepest
  descent has over its own font's: five lines of Calibri 10 in a Calibri 11 workbook are 86px, not 85, and a cell of
  Arial 12 makes its row 21px. A thick top border adds 0.75pt as a thick bottom one does, also on a row without
  cells. Against Excel on 146 customer workbooks, with the fix above: rows that differ went from 98 to 9 of 9,429,
  workbooks with every row as Excel's from 99 to 142, none made wrong.
- **Fix:** wrapped text in a hidden column no longer makes its row hundreds of points tall. It was counted at no width,
  a line for each character; Excel gives it one line. Five rows of customer workbooks at 390pt are Excel's 30 to 72pt
  again.

## 0.9.0

- **Fix:** screen readers give each cell its own column's heading. NVDA in Edge and Chrome read column B's cells under
  column C's heading, because a screen reader matches a cell to its heading by its place in the row. The heading row
  now starts with the corner as each row starts with its number, and every column in view has a cell in each row.
- **Fix:** row heights Excel works out match it again on wrapped text. A formula's text result (such as
  =CONCATENATE) and a word wider than its column now count, lines are counted at Excel's text widths, a merged title's
  font counts toward its row, and a thick bottom border adds Excel's 0.75pt. A crosswalk workbook went from 41 to 60 of
  60 rows as Excel's.
- **Faster opening:** only sheets with a formula saved without its result are parsed on opening (found by scanning
  their bytes); the rest wait until shown. Large workbooks whose other sheets are big open in seconds instead of up to
  a minute.
- **Fast sheet reading:** a sheet's cells are read straight from its bytes instead of a parsed XML tree, and rows of
  formatted empty cells are kept as bands. Workbooks whose sheet is formatted down to the last row (millions of empty
  styled cells) open in 3 to 5 seconds instead of 30 to 57, and in Node without running out of memory. A sheet's XML
  is parsed only when it's first edited.
- **Excel's own row heights and column widths** for the 25 fonts workbooks use most, measured at every half point
  from 6 to 36pt, instead of a formula that was a pixel off for most fonts below 11pt. Fixes Lato and Aptos Narrow 12
  sheets whose columns were 11 to 12% off.
- **Fix:** a row of long wrapped text stops at 409.5pt, Excel's tallest row, instead of growing to thousands of
  points.
- **A sheet's standard row height is Excel's:** the stored default only when the file sets it, else the tallest font
  in the row's formatting, as Excel works it out. On 146 customer workbooks, rows that differ from Excel went from 995
  to 102 and workbooks with every row exact from 68 to 95.
- **Clearer refusals:** a workbook protected by rights management (a sensitivity label) says only Excel, signed in
  with access, can open it; a damaged file is no longer called too large.
- **Security:** a row height pass over a sheet whose rows of formatted empty cells alternate styles column by
  column now looks each column's style up by binary search: a crafted sheet of such rows took billions of steps.

## 0.8.3

- **open-metric-fonts 1.1.0.** `OMF_VERSION` is 1.1.0 and the README's setup steps serve that release, whose fonts
  are redrawn without the overlapping and badly spaced letters of 1.0.1. Letter widths and line metrics are unchanged,
  so cells, rows and page breaks are the same; a site moves by serving the 1.1.0 bundle in the folder it names.
- A weekly workflow opens an issue when open-metric-fonts has a newer release.
- **Power Query** is recorded as unsupported, by decision, as VBA is: M isn't run in the editor and the data model
  isn't refreshed. Queries are shown and their M changed here, and refreshed through the host (docs/QUERIES.md).

## 0.8.2

- **Fix:** filter buttons, note marks and note boxes, and a list rule's button and input message are drawn at their
  cells again. They were a row heading's width too far left, so a workbook with wide columns had its filter buttons
  over the headings' text.
- **Notes.** Show/Hide Note and Show All Notes are saved in the file, as Excel saves them, and Review > Notes > Convert
  to Comments turns notes into threaded comments.
- **Security:** a workbook whose parts say they unpack to more than 1 GB is refused before anything is unpacked.

## 0.8.1

- **Pictures, shapes and icons are drawn** on the grid, in print and in PDF, at Excel's place and size. They can be
  selected, moved, sized and deleted as charts can, and Go To Special > Objects selects them all.
- **Rich text.** Format Cells (Ctrl+1) for the selected characters while a cell is edited, and copy and paste keep a
  cell's runs.
- **Cell Styles:** Duplicate, Delete and Merge Styles.
- **Several selected ranges.** Fill, AutoSum, row and column sizes, hiding, Print Selection and the other commands
  that take a selection now act on each range as Excel does, or refuse with Excel's message.
- **Fill > Across Worksheets**, with sheets grouped on the tabs.
- **Hyperlinks:** Browse for File, and Create New Document through the new `onCreateDocument` option.
- **Queries & Connections.** A pane listing the workbook's connections and Power Query queries; Refresh and Refresh
  All through the new `onRefreshQuery` option; a query's M text shown and edited.
- **Display.**
  - East Asian built-in date formats are shown as Excel shows them, not as General.
  - Column widths follow the Normal style font's own digit width, not always Calibri's.
  - Gridlines are hidden under text that runs on into empty cells.
- **Fix:** a merged range is drawn with only its outline's borders. The covered cells' own borders no longer show
  inside it.
- **Macros.** VBA is not supported, by decision: macros are never run, shown or edited. An .xlsm keeps its VBA
  project byte for byte, so Excel still has it.

## 0.8.0

- **Co-editing piece by piece.** Formats, row and column settings, inserted and deleted rows and columns, the sheet
  list and each sheet's cells are shared as separate changes, not as the whole workbook.
- **Locale.** The `locale` option and `setLocale()`: numbers, dates and formulas shown and typed with the locale's
  separators, and the function tip uses the locale's list separator.
- **Text files.**
  - The Text Import box: opening a .txt file, and Data > From Text/CSV at the active cell. Encodings, delimited or
    fixed-width fields, column types and the start row are all handled.
  - The Save As box (F12): .xlsx, .xlsm, .csv with a separator and encoding, .txt and .pdf. Text files are written
    byte for byte as Excel writes them.
- **Clipboard and links.**
  - Pasting keeps other programs' formatting, read from the clipboard's HTML as Excel's Paste reads it.
  - Paste Link between open workbooks, Edit Links, and names that refer to other workbooks.
- **Formatting.**
  - Part of a cell's text in its own font, size or colour, from the Font group while editing.
  - New Cell Style and Modify, in Excel's Style box.
  - @mentions in threaded comments.
  - Find by format, with Choose Format From Cell.
  - Rotated, stacked and shrunk text printed as Excel prints it.
- **Inserting and deleting rows, columns and cells.** These now move what Excel moves:
  - sparklines and data validation rules;
  - Excel 2010 conditional formats and validation rules;
  - pictures and charts that don't move with cells;
  - slicers and timelines, which no longer block the insert or delete;
  - Circle Invalid Data's circles.
- **Other changes.**
  - Notes and threaded comments go with their cells in a sort.
  - SUBTOTAL leaves out rows a filter hides.
  - AutoSum works in filtered lists, in tables and on several areas.
  - Freeze Panes works on a scrolled or split window.
  - Validation rules that read another sheet now work.
- **Formulas.**
  - Regular expressions are matched as PCRE2, with a limit on how much work one search may take.
  - Text functions count an emoji as one character in workbooks made by Excel.
  - DATE and DAYS360 treat February 1900 as Excel does, and ACCRINT and ARRAYTOTEXT give Excel's answers in their
    edge cases.
- **Fixes.**
  - Fonts written with `<u val="none"/>` are no longer drawn underlined.
  - Rich text keeps font settings the editor doesn't model.
- **Security.** A review of this release found and fixed:
  - a relationship id from a file used as a regular-expression pattern;
  - validation rules from a file that could write unexpected XML;
  - clipboard CSS that took far too long to read;
  - regular-expression replaces whose total work had no limit.

## 0.7.1

- The README shows the latest release, the npm version, CI and the licence as badges, on GitHub and on npm.

## 0.7.0

- **Tables.**
  - Drawn in their table style on screen, in print and in PDF: Excel's 60 built-in styles or the workbook's own.
  - Insert > Table, Ctrl+T and Format as Table, with the Table Design tab: name, resize, convert to range, header and
    total rows, banding, first and last column, filter buttons and the style gallery.
  - A table's own buttons filter and sort it. Excel reads back every table the editor makes (33 of 33).
- **Cell Styles:** Excel's 47 built-in cell styles in the Home tab's gallery.
- **Outlines.**
  - The outline bar beside the headings, sized as Excel's, with its level and +/− buttons.
  - Group and Ungroup (Shift+Alt+Right and Left), Show and Hide Detail, Auto Outline, Clear Outline, the automatic
    styles and Ctrl+8.
  - Data > Subtotal and Remove All, as Excel inserts and formats them.
- **ACCRINT** matches Excel in all 600 measured cases. FORECAST.ETS and its family stay missing: what was found of
  Excel's method is in docs/CALC.md.
- **Security.** A review of this release found and fixed:
  - crafted workbooks that hung the page: a negative table-style stripe size, a whole-sheet table, a huge outline
    level or column span;
  - XML that a crafted theme font name could add to a saved file.
  - Table looks are now worked out a screen at a time.
  - MAX, MIN and the other places that took the largest of a list no longer fail past 125,000 items.
  - ACCRINT gives #NUM! past 9999-12-31, as Excel does.
- **Maintainability:** one shared XML escape, the outline's cell styles declared as data, every module listed in
  docs/ARCHITECTURE.md, and more robust browser tests.

## 0.6.0

- **Charts.**
  - **Select Data:** change a chart's data range, Switch Row/Column, and add, edit, remove and reorder series (34 of
    34 changes written as Excel writes them).
  - **Format Chart (Ctrl+1):** axis titles; fills, lines and fonts of every part; combo charts and the secondary axis
    (33 of 33 as Excel writes them). Charts with their own formatting are drawn in it.
- **Sparklines** are drawn on screen, in print and in PDF export, and can be inserted and edited on the Sparkline tab,
  with Excel's 36 styles.
- **Draw Borders and More Colors:**
  - Draw Border, Draw Border Grid and Erase Border, with Line Color and Line Style;
  - a custom colour for fill, font and line, kept in Recent Colors.
- **Function Arguments:**
  - Excel's box after Insert Function, with a description of every function and argument;
  - references picked on the sheet, each argument's kind shown, and text quoted as Excel quotes it;
  - AutoSum > More Functions leads into it.
- **The Name Box** shows a selected name, and lists the names to go to.
- **Rich text** is shown formatted while a cell is edited.
- **Saved sorts:** the last sort is saved with the sheet as Excel saves it, in a table's part for a table. It follows
  inserted and deleted rows and columns.
- **Fonts:** metric twins for all 151 open-metric-fonts families where the computer lacks the font. PDF export embeds
  the served twins.
- **Fixed:**
  - a rich text run's colour, which was saved as `[object Object]`;
  - VLOOKUP with an empty table argument, which now gives #N/A as Excel does.
- **Housekeeping:**
  - the largest source files split into smaller modules;
  - the workflows' actions pinned to their release commits, with Dependabot keeping them current;
  - a favicon for the demo.

## 0.5.2

- **Fixed: right click on a chart.** On Windows the chart's menu (Edit Chart..., Delete) was replaced by the cell
  menu (Cut, Copy, Paste...) when the button was let go. The chart's menu now stays open.

## 0.5.1

The first release published from GitHub, with npm provenance. It has the security fixes below; 0.5.0, published by
hand from an earlier commit before them, should not be used.

An editor for Excel workbooks that runs in the browser, matched to Excel by measuring Excel's own
output. `docs/FEATURES.md` has the details, ribbon tab by ribbon tab.

- **Opening and saving.** It opens .xlsx, .xlsm, .xltx, .xltm and .csv files, including workbooks saved with a
  password. Saving rewrites only the parts that were changed; every other part goes back byte for byte, macros
  included. A sheet can also be saved as CSV.
- **Looks.** The grid is laid out as Excel lays it out: column widths, row heights, fonts, fills, borders, number
  formats, conditional formatting (data bars, colour scales, icon sets), charts, pictures, notes and comments.
  Sparklines are kept in the file, but not drawn yet. Each was checked against Excel's PDFs.
- **Printing.**
  - Printing and `exportPdf` follow Excel's page setup: margins, scaling, fit to page, print titles, page breaks, and
    headers and footers with pictures.
- **Calculation.**
  - 500 of Excel's 519 functions, with dynamic arrays, LET, LAMBDA, table references and 3D references.
  - 1914 of 1914 test formulas give Excel's results.
  - Evaluate Formula, tracing precedents and dependents, and error checking.
- **Editing.**
  - Excel's ribbon, classic or simplified, its keys and its dialog boxes.
  - Format Cells, Find and Replace (formats included) and Go To Special.
  - Fill: the fill handle, series, Flash Fill and custom lists.
  - Paste Special, Sort, Filter, Remove Duplicates and Text to Columns.
  - Data Validation and Conditional Formatting rules.
  - Rows, columns and sheets inserted, deleted, hidden and moved, with references following.
  - Defined names, tables, PivotTables (made and refreshed), hyperlinks, notes and comments.
  - Sheet and workbook protection.
  - AutoCorrect.
- **Working with others.** Co-editing over Yjs (`open-xlsx-editor/collab`). An agent interface and an MCP server
  (`open-xlsx-editor-mcp`) let AI assistants read and edit workbooks, with every change reviewed before saving.
- **Hosting.** One script and one stylesheet, run under a strict Content-Security-Policy, with nothing fetched from
  another host. There are light and dark themes, and keyboard and screen reader support checked with axe.
- **Security.** No CodeQL code scanning or Dependabot alerts are open. Typed entries and formulas that could make
  the parser slow are read in linear time, and rich text attributes are escaped (`test/scanning.test.js`).
