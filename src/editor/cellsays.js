// What a screen reader hears of a cell besides its value: its error indicator, and the filter button on a heading.
import { ERROR_TEXT } from '../ooxml/errorcheck.js';

/** The filter with a button on cell (r, c), the sheet's AutoFilter or a table's own (`st.tableFilters`), or null. */
export function filterAt(st, r, c) {
  const on = (f, hidden) => f && f.r0 === r && c >= f.c0 && c <= f.c1 && !hidden?.has(c - f.c0);
  if (on(st.sheet?.autoFilter)) return st.sheet.autoFilter;
  return (st.tableFilters || []).find((t) => on(t.filter, t.hidden))?.filter || null;
}

/** The cell's description ('' for none). A note's own text goes before it (notemarks.js). */
export function cellSays(st, r, c) {
  const out = (st.errors?.get(`${r},${c}`) || []).map((f) => ERROR_TEXT[f]);
  const f = filterAt(st, r, c);
  // (The same test as the button's own look, filterbuttons.js.)
  if (f) out.push(f.columns.has(c) && !f.columns.get(c).other ? 'Filtered, filter button' : 'Filter button');
  return out.join(' ');
}
