# Accessibility conformance (DRAFT): Section 508 / WCAG 2.1 AA

Scope: the editor's own interface (ribbon, menus, the grid, sheet tabs, Name Box and formula bar, dialogs, Find and
Replace, charts as screen readers get them) as built in this repository. A workbook's content is its author's: a
missing alt text or a header-less table in a sheet is theirs to fix (Excel's Check Accessibility isn't built yet:
docs/FEATURES.md).

**Method.** Rendered-page testing in Chromium on every `npm run test:e2e`, reading the code, and automated NVDA runs in
Microsoft Edge on Windows (NVDA 2026.3 portable, its speech read from its log). No human listener, JAWS, Narrator,
voice control or magnifier yet. The NVDA harness is kept outside the repository: it sends real keys through the OS, so
it runs only when the owner says they're away, and only into its own window (LESSONS.md).

An earlier NVDA pass found cells read under the wrong column's heading (fixed in 0.9.0, CHANGELOG).

NVDA run of 2026-12-18, on basic.xlsx. Heard as expected: moving through cells, a selected range ("A1 to B2 selected"),
a merged cell, an empty one; typing, F2 and Enter; copy, paste and undo; F6 to the ribbon, its tabs ("Insert, tab,
selected, 2 of 7"), buttons, menus and toggles; a cell's menu ("Cut, 1 of 11"); Find's matches; the Go To, Format Cells
and Sort boxes with their fields, and the cell again on Esc; the sheet tabs. Fixed by this run:
- Ctrl+B, I, U and 5, and Delete, said nothing: now "Bold on", "Bold off", "Cleared H2".
- The active cell was read in the middle of the ribbon's tabs: Insert's and Review's panels were shorter than the
  others, so going to them resized and redrew the sheet. Every tab has one height now, as Excel's.
- The API's `select()` while a cell was edited put the entry into the newly selected cell.

NVDA run of 2026-12-31, on tables.xlsx, notes.xlsx, charts.xlsx, drawings.xlsx and basic.xlsx. Heard as expected: a
cell's note and comment thread with its value, and the boxes that edit them; Resize Table and Create Table; Data
Validation, Text to Columns, Remove Duplicates, Advanced Filter, Subtotal, PivotTable, Insert Hyperlink, Create
Sparklines, Insert Function, Name Manager, New Name, Evaluate Formula, Error Checking, the Watch Window, Protect Sheet,
Protect Workbook, Zoom and Save As, each with its title, fields, values and states, and the cell again on Esc; a chart's
menu and Select Data. Fixed by this run:
- a table's filter couldn't be opened from the keyboard: Alt+Down on its heading moved down a cell (it opened the
  sheet's AutoFilter only). It opens the table's now;
- a heading with a filter didn't say so: "Filter button", or "Filtered, filter button";
- a chart picked said only "Chart 1": its kind, title and alt text now, and a picture's or shape's kind and alt text;
- an object moved with the arrow keys said nothing: "Chart 2 moved to P2", or "At the edge of the sheet".

Open: when the active cell is in a hidden row or column (Error Checking can go to one), no cell is drawn for NVDA to
read, and it reads the whole sheet.

Open: NVDA reads a cell's row and column by the grid's own count, which takes in the headings, so A1 is "row 2, A,
column 2" before the editor's own message says "A1". `aria-rowindextext` and `aria-colindextext` made it "A 1" when
tried, but they are ARIA 1.3's and axe-core (4.14.1, the newest) reports each as an invalid attribute, 665 on one
sheet, in any host page's scan; to be put in when axe knows them.

Left as they are: a cell's value is read twice, by NVDA from the grid and in the editor's own message; on a change of
sheet, the new sheet's cell is read before its tab is read again; and NVDA takes the first Esc to leave its focus mode,
so Esc is pressed twice to cancel an edit or close Find.

The rule for every row: *Supports* only with evidence (a test, a file); anything untested that could plausibly fail is
*Partially Supports*, with what would settle it.

Evidence that runs on every `npm run test:e2e`:
- `test/a11y.mjs`: axe-core (WCAG 2.0 and 2.1 A and AA rules) on the editor with a workbook open, light and dark, at
  1280 and 320 px; on 22 dialogs and menus (Sort, Find and Replace, Data Validation, Name Manager, PivotTable,
  Password and more), each with its first field focused; the grid as a labelled ARIA grid, the sheet tabs as a
  tablist, the ribbon's tabs each controlling their panel; label in name on every ribbon tab.
- `test/a11y-more.mjs`: a scan of every control outside the grid on every ribbon tab (no name, a name that hides the
  visible label, a target under 24 px, a positive tabindex, a control inside aria-hidden, a broken id reference); icon
  and field-border contrast; reflow at 320 and 700 px; WCAG's text-spacing values; a status message reaching the
  live region. Floors make it fail if it stops finding the controls. It found 15 targets under 24 px and field
  borders at 1.5:1 when first run (December 2026); both fixed.

| Criterion | Level | Remark | Evidence | What would close the gap |
|---|---|---|---|---|
| 1.1.1 Non-text content | Supports | Ribbon icons are hidden from screen readers and every button has a text name. A chart is given to screen readers as a figure with its title and kind, and its data as a table. | `src/editor/ribbonkit.js`, `src/editor/chartview.js`, `test/a11y-more.mjs` | |
| 1.3.1 Info and relationships | Partially Supports | The grid is an ARIA grid with row and column counts, each cell read under its column's heading, merged cells too (NVDA run); ribbon tabs, sheet tabs and menus carry their roles. | `test/a11y.mjs`, `test/a11y-more.mjs`, NVDA run | Rows and columns read by the sheet's own numbers; a JAWS pass. |
| 1.4.3 Contrast (minimum) | Supports | Interface text passes in light and dark. Cell text keeps the workbook's colours. | `test/a11y.mjs` (axe color-contrast, both schemes) | |
| 1.4.4 Resize text / 1.4.10 Reflow | Supports | At 700 and 320 CSS px (200% and 400% zoom) the ribbon stays one row, groups that don't fit are behind its More button, and nothing but the grid (a two-dimensional layout, exempt) scrolls sideways. | `test/a11y.mjs`, `test/a11y-more.mjs` | |
| 1.4.11 Non-text contrast | Supports | Ribbon icons and the borders of the ribbon's lists, the Name Box and the formula bar measure at least 3:1, light and dark (the borders were 1.5:1 and were darkened); focus outlines are solid. | `test/a11y-more.mjs`, `src/editor/editor.css` (`--oxe-field-line`) | |
| 1.4.12 Text spacing | Supports | With WCAG's text-spacing values on the ribbon, sheet tabs and formula bar, no button, tab or group label's text is cut off. | `test/a11y-more.mjs` | |
| 2.1.1 Keyboard | Supports | Every ribbon control, menu, dialog and the grid work from the keyboard; F6 moves between the sheet and the ribbon, Shift+F10 opens a cell's, chart's or picture's menu, Ctrl+Alt+5 reaches the objects on a sheet. | `src/editor/ribbon.js`, `src/editor/interact.js`, `src/editor/chartpick.js`, `test/editing.mjs` | |
| 2.1.2 No keyboard trap | Supports | Esc closes menus and dialogs and returns focus; Esc in the ribbon goes back to the sheet. | `test/a11y.mjs`, `test/editing.mjs` | |
| 2.1.4 Character key shortcuts | Supports | Typing into a cell is Excel's own model; every command shortcut uses Ctrl, Alt, Shift or a function key. | `src/editor/interact.js` | |
| 2.4.3 Focus order | Partially Supports | Dialogs focus their first field and give focus back on close; Tab follows the ribbon's layout; heard in NVDA for Go To, Format Cells, Sort, Find and a cell's menu. | `test/a11y.mjs`, NVDA run | A JAWS pass; a human review. |
| 2.4.7 Focus visible | Supports | `:focus-visible` outlines on the ribbon, menus, Name Box and formula bar; the grid draws its active cell. | `src/editor/editor.css` | |
| 2.5.3 Label in name | Supports | Every ribbon button's name contains the words it shows. | `test/a11y.mjs`, `test/a11y-more.mjs` | |
| 2.5.8 Target size (WCAG 2.2) | Supports | Every control outside the grid is at least 24 px (split buttons' arrows and the Name Box's arrow were widened from 16 and 18 px). The grid's cells are the sheet's own sizes. | `test/a11y-more.mjs`, `src/editor/editor.css` | |
| 3.1.1 Language of page | Not Applicable | The host page sets its language; a workbook has no document language to take. | | |
| 4.1.2 Name, role, value | Partially Supports | Tabs have `aria-selected`, menu buttons `aria-expanded`, toggles (Bold, Wrap Text...) `aria-pressed`; no control without a name. Tabs, menu buttons, toggles, lists and fields heard with their state in NVDA. | `src/editor/ribbonkit.js`, `test/a11y.mjs`, `test/a11y-more.mjs`, NVDA runs | A cell in a hidden row or column read; a JAWS pass. |
| 4.1.3 Status messages | Partially Supports | Find's result count is a status; picking, moving and deleting objects, commands not available and similar messages are announced through the page's live region (a fresh alert each time, so NVDA reads it while it reads the selection). Heard in NVDA: the cell moved to, bold and italic on and off, cleared, copied, pasted, undone, no objects. | `src/editor/live.js`, `src/editor/findbar.js`, `test/a11y-more.mjs`, NVDA runs | Find's count heard. |

## Not done yet
- NVDA over the boxes not named above (Conditional Formatting, Page Setup, Edit Chart and Format Chart among them);
  JAWS with Chrome, Narrator with Edge; magnifier, Windows High Contrast, voice control.
- Check Accessibility for a workbook's own content.
- A full VPAT 2.5 Rev 508 document built from these rows.
