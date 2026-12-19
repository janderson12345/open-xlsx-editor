// The sheet grid, virtualised: only the rows and columns in view (and a few around them) are in the DOM, redrawn from
// the sparse cell store as the view scrolls. The scroll position is the one source of truth for what is drawn.
//
// Layout: .oxe-grid scrolls; inside it .oxe-sheet is as large as the whole grid. The column headings are one row stuck
// to the top (position: sticky), each row's heading is stuck to the left inside its row, and cells sit at their sheet
// coordinates. Geometry goes through custom properties (--oxe-x, --oxe-y, --oxe-w, --oxe-h), never through styles
// written for state.
import { setVars, div } from './dom.js';
import { sheetGeometry, mdwOf, OVERSCAN } from './geometry.js';
import { drawColumnHeadings, drawPanes, drawGridlines, drawRows, drawGuide } from './gridlayers.js';
import { columnFitWidth } from './cells.js';
import { decorations } from './decor.js';
import { drawErrorButton } from './errbutton.js';
import { autoRowHeights, rowDescents } from './rowheights.js';
import { drawSelection, drawMarks, rangeBox, handleCorner } from './selection.js';
import { arrowLayer, drawArrows } from './arrows.js';
import { drawPeers } from './peers.js';
import { drawFilterButtons } from './filterbuttons.js';
import { drawNoteMarks } from './notemarks.js';
import { drawValidation } from './dvmarks.js';
import { circleLayer, drawCircles } from './dvcircles.js';
import { drawDrawings } from './drawview.js';
import { drawOutline } from './outlinebar.js';
import { cellDisplay } from '../ooxml/numfmt.js';
import { colChars } from '../ooxml/units.js';


/** The range of rows and columns in view (with overscan), from the scroll position. */
function visibleWindow(st) {
  const { view, rows, cols, rowHeadW, colHeadH } = st;
  const z = (st.zoom || 100) / 100;
  const top = view.scrollTop / z;
  const left = view.scrollLeft / z;
  const w = Math.max(0, view.clientWidth / z - rowHeadW);
  const h = Math.max(0, view.clientHeight / z - colHeadH);
  return {
    r0: Math.max(0, rows.indexAt(top) - OVERSCAN),
    r1: Math.min(rows.count - 1, rows.indexAt(top + h) + OVERSCAN),
    c0: Math.max(0, cols.indexAt(left) - OVERSCAN),
    c1: Math.min(cols.count - 1, cols.indexAt(left + w) + OVERSCAN),
  };
}

function draw(st, force = false) {
  const win = visibleWindow(st);
  const last = st.win;
  if (!force && last && last.r0 === win.r0 && last.r1 === win.r1 && last.c0 === win.c0 && last.c1 === win.c1) return;
  st.win = win;
  drawColumnHeadings(st, win);
  drawOutline(st, win);
  const { fills, edges } = decorations(st, win);
  st.fills.replaceChildren(...fills);
  // (The cells first: text running on over empty cells hides the gridlines it crosses, cells.js runGaps.)
  st.gaps = new Map();
  drawRows(st, win);
  drawGridlines(st, win);
  st.edges.replaceChildren(...edges);
  drawPeers(st);
  drawSelection(st);
  drawMarks(st);
  drawArrows(st);
  drawCircles(st);
  drawFilterButtons(st, win);
  drawErrorButton(st);
  drawNoteMarks(st, win);
  drawDrawings(st, win);
  drawValidation(st);
  if (st.panes) drawPanes(st, win);
  markActive(st);
}

/** The active cell named as the grid's active descendant, while the grid has the focus. (Not otherwise: a redraw makes
 *  the cell anew, and NVDA then read it in the middle of the ribbon's tabs and the sheet tabs, where the focus was.) */
function markActive(st) {
  const active = st.sel && st.idBase && document.activeElement === st.view ? document.getElementById(`${st.idBase}-${st.sel.ar}-${st.sel.ac}`) : null;
  if (active) st.view.setAttribute('aria-activedescendant', active.id);
  else st.view.removeAttribute('aria-activedescendant');
}

let gridCount = 0;

/** The outline of the cells copied or cut. */
function drawClip(st) {
  st.clipLayer.replaceChildren(...(st.clip ? [rangeBox(st, st.clip.r0, st.clip.c0, st.clip.r1, st.clip.c1, 'oxe-clip')] : []));
}

/** A grid of one sheet in `host`. Returns the handle the editor and the tests use. */
export function createGrid(host, { sheet, label = 'Sheet', looks = {}, readOnly = true }) {
  const view = div('oxe-grid', 'grid');
  view.tabIndex = 0;
  view.setAttribute('aria-readonly', String(readOnly));
  view.setAttribute('aria-label', label);
  const canvas = div('oxe-sheet');
  const colheads = div('oxe-colheads', 'row');
  colheads.setAttribute('aria-rowindex', '1');
  // (The corner is the heading of the row numbers' column: the heading row's first cell, as each row's first is its
  // number, so that every column's heading has the same place in its row as the column's cells; drawRows.)
  const corner = div('oxe-corner', 'columnheader');
  corner.setAttribute('aria-colindex', '1');
  corner.setAttribute('aria-label', 'Row');
  const lines = div('oxe-lines');
  lines.setAttribute('aria-hidden', 'true');
  // (Fills over the gridlines and under the text, borders over the text.)
  const fills = div('oxe-fills');
  fills.setAttribute('aria-hidden', 'true');
  const body = div('oxe-rows');
  const edges = div('oxe-edges');
  edges.setAttribute('aria-hidden', 'true');
  // (The selection overlay sits over the borders and under the sticky headings.)
  const overlay = div('oxe-overlay');
  overlay.setAttribute('aria-hidden', 'true');
  // (Layers of their own for the selection and a formula's ranges: redrawing them leaves an in-cell editor alone. Other
  // people's cursors in a co-edited workbook go under this editor's selection.)
  const peerLayer = div('oxe-layer');
  const selLayer = div('oxe-layer');
  const markLayer = div('oxe-layer');
  const clipLayer = div('oxe-layer');
  // (Formulas > Trace Precedents and Trace Dependents: their arrows, arrows.js.)
  const traceLayer = arrowLayer();
  // (Data > Data Validation > Circle Invalid Data: its ovals, dvcircles.js.)
  const circles = circleLayer();
  overlay.append(peerLayer, selLayer, markLayer, clipLayer, traceLayer, circles);
  // (Frozen panes: the rows above the freeze stuck under the column headings, the columns left of it beside the row
  // headings, the corner where they meet; each its own set of layers, hidden from assistive technology: the sheet's
  // own cells are under them.)
  const pane = (cls) => {
    const wrap = div(`oxe-pane ${cls}`);
    wrap.setAttribute('aria-hidden', 'true');
    const inner = div('oxe-pane-inner');
    const layers = { lines: div('oxe-lines'), fills: div('oxe-fills'), body: div('oxe-rows'), edges: div('oxe-edges'), selLayer: div('oxe-layer'), filterLayer: div('oxe-filters'), noteLayer: div('oxe-notes'), objLayer: div('oxe-charts') };
    layers.objLayer.setAttribute('aria-hidden', 'true');
    const over = div('oxe-overlay');
    over.append(layers.selLayer);
    inner.append(layers.lines, layers.fills, layers.body, layers.edges, over, layers.objLayer, layers.noteLayer, layers.filterLayer);
    wrap.append(inner);
    return { wrap, inner, ...layers };
  };
  const panes = { top: pane('oxe-pane-top'), left: pane('oxe-pane-left'), corner: pane('oxe-pane-corner') };
  panes.top.inner.prepend(panes.corner.wrap);
  const pinHeads = div('oxe-colheads-pin');
  // (The frozen columns' headings drawn again to stay in place: for the eye only, the heading row having them already.)
  pinHeads.setAttribute('aria-hidden', 'true');
  pinHeads.append(div('oxe-colheads-pin-inner'));
  // (The AutoFilter's buttons: over the cells, clickable, out of the tab order and hidden from assistive technology.)
  const filterLayer = div('oxe-filters');
  // (Excel's error button beside the active cell: errormenu.js.)
  const errLayer = div('oxe-filters');
  filterLayer.setAttribute('aria-hidden', 'true');
  // (Notes: their marks and boxes in a layer hidden from assistive technology, which hears each note as its cell's
  // description from the hidden texts.)
  const noteLayer = div('oxe-notes');
  noteLayer.setAttribute('aria-hidden', 'true');
  // (A data validation list's button and input message: the same.)
  // (Charts float over the cells; a screen reader is given each as a figure outside the grid instead.)
  const chartLayer = div('oxe-charts');
  chartLayer.setAttribute('aria-hidden', 'true');
  const dvLayer = div('oxe-dv');
  dvLayer.setAttribute('aria-hidden', 'true');
  const noteTexts = div('oxe-note-texts');
  noteTexts.hidden = true;
  canvas.append(colheads, panes.top.wrap, panes.left.wrap, lines, fills, body, edges, overlay, chartLayer, noteLayer, filterLayer, errLayer, dvLayer, noteTexts);
  view.appendChild(canvas);
  host.appendChild(view);
  const st = { view, canvas, colheads, corner, lines, fills, body, edges, overlay, peerLayer, selLayer, markLayer, clipLayer, arrowLayer: traceLayer, circleLayer: circles, filterLayer, errLayer, noteLayer, noteTexts, dvLayer, chartLayer, panes, pinHeads, freeze: { rows: 0, cols: 0 }, zoom: 100, paneW: 0, paneH: 0, idBase: `oxe-g${++gridCount}`, sel: null, sheet: null, win: null, frame: 0, classOf: looks.classOf, deco: looks.deco, date1904: looks.date1904, color: looks.color, hiddenAt: looks.hiddenAt, runStyle: looks.runStyle };
  view.id = st.idBase; // (the sheet tabs' aria-controls; cell ids add to it)

  /** Show another sheet (`nextLooks`: its workbook's cell format classes and decorations, from cellstyles.js). */
  const measure = (next, nextLooks) => {
    const auto = autoRowHeights(next, nextLooks.deco, sheetGeometry(next).cols);
    Object.assign(st, { sheet: next, win: null, classOf: nextLooks.classOf, deco: nextLooks.deco, date1904: nextLooks.date1904, color: nextLooks.color, hiddenAt: nextLooks.hiddenAt, runStyle: nextLooks.runStyle, rowDesc: rowDescents(next, nextLooks.deco) }, sheetGeometry(next, { auto }));
    view.setAttribute('aria-rowcount', String(st.rows.count + 1));
    view.setAttribute('aria-colcount', String(st.cols.count + 1));
    setVars(view, { '--oxe-rowhead-w': st.rowHeadW, '--oxe-colhead-h': st.colHeadH, '--oxe-outline-w': st.outlineW, '--oxe-outline-h': st.outlineH });
    view.classList.toggle('oxe-noheads', !st.heads);
    setVars(canvas, { '--oxe-sheet-w': st.rowHeadW + st.cols.end, '--oxe-sheet-h': st.colHeadH + st.rows.end });
    applyView(next.freeze, next.zoom);
  };
  /** Frozen rows and columns and the zoom (percent) applied: the panes sized, the sheet scaled. */
  const applyView = (freeze = { rows: 0, cols: 0 }, zoom = 100) => {
    // (top and left: where the frozen rows and columns start, the window's first row and column when they were frozen;
    // those before them can't be scrolled to while frozen, as in Excel.)
    st.freeze = { rows: freeze.rows || 0, cols: freeze.cols || 0, top: freeze.rows ? freeze.top || 0 : 0, left: freeze.cols ? freeze.left || 0 : 0 };
    st.zoom = zoom || 100;
    st.paneY0 = st.rows.start(st.freeze.top);
    st.paneX0 = st.cols.start(st.freeze.left);
    st.paneH = st.freeze.rows ? st.rows.start(st.freeze.top + st.freeze.rows) - st.paneY0 : 0;
    st.paneW = st.freeze.cols ? st.cols.start(st.freeze.left + st.freeze.cols) - st.paneX0 : 0;
    view.classList.toggle('oxe-frozen-rows', !!st.freeze.rows);
    view.classList.toggle('oxe-frozen-cols', !!st.freeze.cols);
    setVars(view, { '--oxe-pane-h': st.paneH, '--oxe-pane-w': st.paneW, '--oxe-pane-y0': st.paneY0, '--oxe-pane-x0': st.paneX0 });
    clampScroll();
    canvas.style.zoom = st.zoom === 100 ? '' : String(st.zoom / 100);
  };
  /** A point of the view in the sheet's own coordinates: x past the row headings and y past the column headings
   *  (negative over them), at the zoom, frozen panes not scrolled. */
  const toContent = (lx, ly) => {
    const z = st.zoom / 100;
    let x = lx / z - st.rowHeadW;
    let y = ly / z - st.colHeadH;
    if (x >= st.paneW) x += view.scrollLeft / z; else if (x >= 0) x += st.paneX0;
    if (y >= st.paneH) y += view.scrollTop / z; else if (y >= 0) y += st.paneY0;
    return { x, y };
  };
  /** Kept from scrolling above or left of where the frozen rows and columns start. */
  const clampScroll = () => {
    const z = st.zoom / 100;
    if (st.paneY0 && view.scrollTop < st.paneY0 * z) view.scrollTop = st.paneY0 * z;
    if (st.paneX0 && view.scrollLeft < st.paneX0 * z) view.scrollLeft = st.paneX0 * z;
  };
  const setSheet = (next, nextLabel = label, nextLooks = { classOf: st.classOf, deco: st.deco, date1904: st.date1904, color: st.color, hiddenAt: st.hiddenAt, runStyle: st.runStyle }) => {
    measure(next, nextLooks);
    view.setAttribute('aria-label', nextLabel);
    view.scrollTop = 0;
    view.scrollLeft = 0;
    // (Opened where the file left it, as Excel opens a sheet: the scrolled pane's first cell, or the window's.)
    const to = next.scrolledTo;
    if (to && (to.r || to.c)) {
      const z = st.zoom / 100;
      view.scrollTop = Math.max(st.paneY0, st.rows.start(to.r) - st.paneH) * z;
      view.scrollLeft = Math.max(st.paneX0, st.cols.start(to.c) - st.paneW) * z;
    }
    clampScroll();
    draw(st, true);
  };
  const onScroll = () => {
    clampScroll();
    if (st.frame) return;
    st.frame = requestAnimationFrame(() => { st.frame = 0; draw(st); });
  };
  view.addEventListener('scroll', onScroll, { passive: true });
  view.addEventListener('focus', () => markActive(st));
  view.addEventListener('blur', () => view.removeAttribute('aria-activedescendant'));
  const resize = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(() => draw(st)) : null;
  resize?.observe(view);
  setSheet(sheet, label, looks);

  // (A note's box opens while the pointer rests on its cell, as Excel's does; Shift+F2 keeps it open.)
  let rest = 0;
  const showNote = (key, pinned = false) => {
    if (st.noteOpen === key && st.notePinned === pinned) return;
    st.noteOpen = key;
    st.notePinned = pinned;
    drawNoteMarks(st, st.win);
  };
  view.addEventListener('mousemove', (e) => {
    const rect = view.getBoundingClientRect();
    const { x, y } = toContent(e.clientX - rect.left, e.clientY - rect.top);
    const key = x < 0 || y < 0 ? null : `${st.rows.indexAt(y)},${st.cols.indexAt(x)}`;
    if (key === st.noteHover) return;
    st.noteHover = key;
    clearTimeout(rest);
    if (key && st.notes?.has(key)) rest = setTimeout(() => showNote(key), 250);
    else if (st.noteOpen && !st.notePinned) showNote(null);
  });
  view.addEventListener('mouseleave', () => { clearTimeout(rest); st.noteHover = null; if (st.noteOpen && !st.notePinned) showNote(null); });

  return {
    el: view,
    setSheet,
    /** The rows and columns drawn now ({ r0, r1, c0, c1 }, 0-based, overscan included). */
    window: () => ({ ...st.win }),
    /** Scroll so that cell (r, c) is at the top left, and draw at once. */
    scrollToCell(r, c) {
      const z = st.zoom / 100;
      view.scrollTop = Math.max(st.paneY0, st.rows.start(r) - st.paneH) * z;
      view.scrollLeft = Math.max(st.paneX0, st.cols.start(c) - st.paneW) * z;
      draw(st);
    },
    /** Frozen rows and columns ({ rows, cols }) and the zoom (percent), as the sheet's view has them. */
    setView({ freeze, zoom } = {}) {
      applyView(freeze ?? st.freeze, zoom ?? st.zoom);
      draw(st, true);
      drawClip(st);
    },
    /** The view as shown: { freeze, zoom, showFormulas, showGridLines, showHeadings, printGridLines, printHeadings, topLeft } (topLeft: the first cell of the scrolled part). */
    view: () => {
      const z = st.zoom / 100;
      return { freeze: { ...st.freeze }, zoom: st.zoom, showFormulas: !!st.sheet?.showFormulas, showGridLines: st.sheet?.showGridLines !== false, showHeadings: !!st.heads, printGridLines: !!st.sheet?.page?.gridLines, printHeadings: !!st.sheet?.page?.headings, topLeft: { r: st.rows.indexAt(view.scrollTop / z + st.paneH), c: st.cols.indexAt(view.scrollLeft / z + st.paneW) } };
    },
    /** Outline the cells copied or cut, dashed, until they are pasted or let go ({ r0, c0, r1, c1 }; null for none). */
    setClip(rect) {
      st.clip = rect;
      drawClip(st);
    },
    /** The tracer arrows (arrows.js drawArrows; [] for none). */
    setArrows(arrows) {
      st.arrows = arrows;
      drawArrows(st);
    },
    /** Circle Invalid Data's cells ([{ r, c }]; [] for none: dvcircles.js). */
    setCircles(cells) {
      st.circles = cells;
      drawCircles(st);
    },
    /** Outline a formula's ranges (selection.js drawMarks; [] for none). */
    setMarks(marks) {
      st.marks = marks;
      drawMarks(st);
    },
    /** Other people's cursors on this sheet (peers.js; [] for none), drawn. */
    setPeers(peers) {
      st.peers = peers;
      drawPeers(st);
    },
    /** Show a selection (selection.js; null for none) and draw it. */
    setSelection(sel) {
      st.sel = sel;
      draw(st, true);
    },
    /** What the sheet's conditional formats give its cells (ooxml/condformat.js conditionalLooks), drawn. */
    setConditional(looks) {
      st.cond = looks;
      draw(st, true);
    },
    /** What the sheet's tables draw in their styles (ooxml/tablestyle.js tableLooks: "r,c" => look) and their filter
     *  buttons ([{ name, filter, hidden }]), drawn. */
    setTables(looks, filters = []) {
      st.tables = looks;
      st.tableFilters = filters;
      draw(st, true);
    },
    /** What the sheet's sparklines show (ooxml/sparklines.js sparklineLooks: "r,c" => sparkline), drawn. */
    setSparklines(sparks) {
      st.sparks = sparks;
      draw(st, true);
    },
    /** The cells with an error indicator (ooxml/errorcheck.js errorFlags: "r,c" => [rules]), marked. */
    setErrors(flags) {
      st.errors = flags;
      draw(st, true);
    },
    /** The sheet's notes and comment threads (ooxml/notes.js readNotes), marked and described. */
    setNotes(notes) {
      st.notes = notes;
      st.noteOpen = null;
      draw(st, true);
    },
    /** Shift+F2: cell (r, c)'s note shown beside it, or hidden again; false when it has none. */
    /** Review > Show All Notes: every note's box shown, or not (as Excel's, a view of the notes, not saved). */
    showAllNotes(on) { st.allNotes = on == null ? !st.allNotes : !!on; drawNoteMarks(st, st.win); return st.allNotes; },
    toggleNote(r, c) {
      const key = `${r},${c}`;
      if (!st.notes?.has(key)) { if (st.noteOpen) showNote(null); return false; }
      showNote(st.noteOpen === key && st.notePinned ? null : key, true);
      return true;
    },
    /** What runs after the charts are drawn (chartpick.js: the picked one's outline put back). */
    onChartsDrawn(fn) { st.onChartsDrawn = fn; },
    /** The sheet's charts (ooxml/charts.js readCharts) and its other drawing objects (pictures, shapes, groups:
     *  ooxml/drawobjects.js readObjects), drawn over the cells in the workbook's theme. */
    setCharts(charts, theme, objects = []) {
      st.charts = charts;
      st.objects = objects;
      st.theme = theme;
      st.chartCache = new Map();
      st.objectCache = new Map();
      draw(st, true);
    },
    /** The active cell's data validation ({ r, c, list, prompt: { title, text } }, or null): a list's button beside
     *  it, the input message under it. */
    setValidation(v) {
      st.validation = v;
      drawValidation(st);
    },
    /** What a click on a list's button does: `fn(button)`. */
    onDropdown(fn) { st.onDropdown = fn; },
    /** What a click on the outline bar's buttons does: fn({ axis, level }) or fn({ axis, line }) (outlinebar.js). */
    onOutline(fn) { st.onOutline = fn; },
    /** What a click on a filter button does: `fn(c, button)`. */
    onFilterButton(fn) { st.onFilter = fn; },
    /** Excel's error button clicked: fn({ x, y }) opens its menu there. */
    onErrorButton(fn) { st.onErrorButton = fn; },
    /** Auto Fill Options at the bottom-right of `area` (null: none); its button clicked, fn({ x, y }). */
    showFillOptions(area) { st.fillOptions = area || null; draw(st, true); },
    onFillOptions(fn) { st.onFillOptions = fn; },
    get fillOptions() { return st.fillOptions || null; },
    /** Where the error button is, if it is shown (Alt+Shift+F10 opens its menu there). */
    errorButtonAt() { const b = st.errLayer?.firstChild; if (!b) return null; const box = b.getBoundingClientRect(); return { x: box.left, y: box.bottom }; },
    /** Show the fill handle on the selection (not on a read-only workbook, or with filling turned off). */
    setFillHandle(on) {
      st.fillHandle = !!on;
      draw(st, true);
    },
    /** Whether a point of the page is on the fill handle (within 4 pixels of the selection's bottom-right corner). */
    fillHandleAt(clientX, clientY) {
      const corner = handleCorner(st);
      if (!corner) return false;
      const rect = view.getBoundingClientRect();
      const { x, y } = toContent(clientX - rect.left, clientY - rect.top);
      const near = 4 / (st.zoom / 100);
      return Math.abs(x - st.cols.start(corner.c + 1)) <= near && Math.abs(y - st.rows.start(corner.r + 1)) <= near;
    },
    /** While the fill handle is dragged: the cells it will fill outlined (null: none). */
    showFill(range) {
      st.filling = range;
      draw(st, true);
    },
    /** The cell under a point of the page: { r, c }, -1 for a heading (or null outside the grid). */
    hitTest(clientX, clientY) {
      const rect = view.getBoundingClientRect();
      const lx = clientX - rect.left;
      const ly = clientY - rect.top;
      if (lx < 0 || ly < 0 || lx > view.clientWidth || ly > view.clientHeight) return null;
      const { x, y } = toContent(lx, ly);
      return { r: y < 0 ? -1 : st.rows.indexAt(y), c: x < 0 ? -1 : st.cols.indexAt(x) };
    },
    /** A cell's box in the sheet's coordinates (the overlay's): { x, y, w, h }. */
    cellRect: (r, c) => ({ x: st.cols.start(c), y: st.rows.start(r), w: st.cols.size(c), h: st.rows.size(r) }),
    /** Scroll as little as needed for cell (r, c) to be in full view, past the headings. */
    scrollIntoView(r, c) {
      // (In the sheet's coordinates at the zoom; a cell in a frozen pane is always in view that way, the others are
      // brought out from under the panes.)
      const z = st.zoom / 100;
      const x = st.cols.start(c);
      const y = st.rows.start(r);
      const w = view.clientWidth / z - st.rowHeadW;
      const h = view.clientHeight / z - st.colHeadH;
      const left = view.scrollLeft / z;
      const top = view.scrollTop / z;
      if (c >= st.freeze.left + st.freeze.cols) {
        if (x - st.paneW < left) view.scrollLeft = Math.max(st.paneX0, x - st.paneW) * z;
        else if (x + st.cols.size(c) > left + w) view.scrollLeft = (x + st.cols.size(c) - w) * z;
      }
      if (r >= st.freeze.top + st.freeze.rows) {
        if (y - st.paneH < top) view.scrollTop = Math.max(st.paneY0, y - st.paneH) * z;
        else if (y + st.rows.size(r) > top + h) view.scrollTop = (y + st.rows.size(r) - h) * z;
      }
      draw(st, true);
    },
    /** Rows in view, for paging. */
    /** The rows and columns in view from the first one, those partly in view counted (Excel's VisibleRange). */
    cellsInView: () => {
      const z = st.zoom / 100;
      const r0 = st.rows.indexAt(view.scrollTop / z + st.paneH);
      const c0 = st.cols.indexAt(view.scrollLeft / z + st.paneW);
      const r1 = st.rows.indexAt(Math.max(0, view.scrollTop / z + view.clientHeight / z - st.colHeadH - 1));
      const c1 = st.cols.indexAt(Math.max(0, view.scrollLeft / z + view.clientWidth / z - st.rowHeadW - 1));
      return { rows: Math.max(1, r1 - r0 + 1 + st.freeze.rows), cols: Math.max(1, c1 - c0 + 1 + st.freeze.cols) };
    },
    rowsInView: () => { const z = st.zoom / 100; return Math.max(1, st.rows.indexAt(view.scrollTop / z + view.clientHeight / z - st.colHeadH) - st.rows.indexAt(view.scrollTop / z + st.paneH)); },
    /** After cells changed: sizes worked out again (row heights follow their fonts), drawn where the view is. */
    refresh() {
      measure(st.sheet, { classOf: st.classOf, deco: st.deco, date1904: st.date1904, color: st.color, hiddenAt: st.hiddenAt, runStyle: st.runStyle });
      draw(st, true);
      drawClip(st);
    },
    /** The heading edge under a point, which a drag resizes: { axis: 'col' | 'row', index, size } (the line before the
     *  edge), or null. Within 4 pixels of the edge, as Excel's cursor changes. */
    edgeAt(clientX, clientY) {
      const rect = view.getBoundingClientRect();
      const lx = clientX - rect.left;
      const ly = clientY - rect.top;
      const near = 4 / (st.zoom / 100);
      const at = toContent(lx, ly);
      const find = (axis, pos) => {
        let i = axis.indexAt(pos);
        if (pos - axis.start(i) <= near && i > 0) i -= 1;
        else if (axis.start(i + 1) - pos > near) return null;
        return i;
      };
      if (ly >= 0 && at.y < 0 && at.x >= 0 && lx <= view.clientWidth) {
        const c = find(st.cols, at.x);
        return c == null ? null : { axis: 'col', index: c, size: st.cols.size(c) };
      }
      if (lx >= 0 && at.x < 0 && at.y >= 0 && ly <= view.clientHeight) {
        const r = find(st.rows, at.y);
        return r == null ? null : { axis: 'row', index: r, size: st.rows.size(r) };
      }
      return null;
    },
    /** While a heading edge is dragged: a line where the edge will be and Excel's tip ("Width: 20.00 (145 pixels)",
     *  "Height: 30.00 (40 pixels)"); no axis takes them away. */
    showGuide(axis, index, size) { drawGuide(st, axis, index, size); },
    /** The pixels AutoFit gives column c: its widest text as shown (a General number in full, the longest line of
     *  wrapped text), measured in each cell's font, plus 9 of padding (docs/SIZES.md); null when the column is empty. */
    fitWidth(c) { return columnFitWidth(st, c); },
    /** AutoFit Row Height's height for row r when wrapped text (merged cells aside) makes it taller than the sheet's
     *  default, in points, which Excel writes (excel-sizes2.ps1: ht="150" without customHeight); else null. */
    fitHeight(r) {
      const line = st.sheet.cells.get(r);
      const merged = (c) => st.sheet.merges.some((m) => r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1);
      if (!line || ![...line].some(([c, cell]) => cell.v != null && !merged(c) && st.deco?.(cell.s || 0)?.align?.wrap)) return null;
      const sheet = { ...st.sheet, rows: new Map([...st.sheet.rows].map(([k, x]) => [k, k === r ? { ...x, customHeight: false } : x])) };
      const auto = autoRowHeights(sheet, st.deco, sheetGeometry(st.sheet).cols);
      return auto.get(r) > auto.standard ? Math.round(auto.get(r) * 4) / 4 : null;
    },
    /** The sheet read again (rows or columns inserted or deleted, or undone): drawn where the view is. */
    setModel(next) {
      measure(next, { classOf: st.classOf, deco: st.deco, date1904: st.date1904, color: st.color, hiddenAt: st.hiddenAt, runStyle: st.runStyle });
      draw(st, true);
      drawClip(st);
    },
    /** The workbook's cell formats changed (new ones added): drawn again with them, where the view is. */
    setLooks(nextLooks) {
      measure(st.sheet, nextLooks);
      draw(st, true);
      drawClip(st);
    },
    /** A cell's text as the grid shows it (a General number to the width of its column). */
    shownText(r, c) {
      const cell = st.sheet.cells.get(r)?.get(c);
      if (!cell) return null;
      const look = st.deco ? st.deco(cell.s || 0) : null;
      return cellDisplay(cell, colChars(st.cols.size(c), mdwOf(st.sheet)), look ? look.code : 'General', st.date1904).text;
    },
    setReadOnly: (flag) => view.setAttribute('aria-readonly', String(flag)),
    /** The overlay element, which an in-cell editor joins. */
    overlay,
    /** Where a column and a row start and how large they are, in pixels (for tests and, later, layout checks). */
    geometry: () => ({ rows: st.rows, cols: st.cols, rowHeadW: st.rowHeadW, colHeadH: st.colHeadH }),
    destroy() {
      resize?.disconnect();
      if (st.frame) cancelAnimationFrame(st.frame);
      view.remove();
    },
  };
}

