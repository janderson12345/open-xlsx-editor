import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { Workbook } from '../src/ooxml/workbook.js';
import { insertChart } from '../src/ooxml/chartnew.js';
import { chartParts } from '../src/ooxml/chartedit.js';
import { readCharts, autoScale } from '../src/ooxml/charts.js';
import { defineName } from '../src/ooxml/names.js';
import { makeCell } from '../src/ooxml/sheetcells.js';
import { parseRange } from '../src/ooxml/refs.js';

// Charts as a report writer leaves them (jsreport's html-to-xlsx, its Excel dashboard example): the table filled with
// more rows than the template had, each series given by a defined name of OFFSET and COUNTA, the chart's caches the
// template's. Excel draws such a chart from the cells the names stand for when it opens the file.

const DATA = [['Region', 'Sales'], ['North', 120], ['South', 95], ['East', 140], ['West', 60]];
function book() {
  const wb = Workbook.fromBytes(new Uint8Array(fs.readFileSync('test/fixtures/basic.xlsx')));
  wb.renameSheet(0, 'Data');
  const sheet = wb.sheet(0);
  for (const r of [...sheet.cells.keys()]) for (const c of [...sheet.cells.get(r).keys()]) wb.setCell(0, { r, c }, null);
  DATA.forEach((row, r) => row.forEach((v, c) => wb.setCell(0, { r, c }, v)));
  wb.setLines(0, 'col', 3, 3, { hidden: false });
  insertChart(wb, 0, parseRange('A1:B5'), 'columnClustered', { at: { r: 1, c: 6 } });
  return wb;
}
const part = (wb) => chartParts(wb, 0)[0].path;
const edit = (wb, fn) => wb.pkg.setText(part(wb), fn(wb.pkg.text(part(wb))));

test('a series given by a defined name is drawn from the cells the name stands for, not the cache', () => {
  const wb = book();
  // (Two more rows than the chart's cache has, as a report fills its table.)
  wb.setCell(0, { r: 5, c: 0 }, 'Central');
  wb.setCell(0, { r: 5, c: 1 }, 75);
  wb.setCell(0, { r: 6, c: 0 }, 'Coast');
  wb.setCell(0, { r: 6, c: 1 }, 30);
  defineName(wb, { name: 'Regions', refersTo: '=OFFSET(Data!$A$2,0,0,COUNTA(Data!$A:$A)-1,1)' });
  defineName(wb, { name: 'Sales', refersTo: '=OFFSET(Data!$B$2,0,0,COUNTA(Data!$B:$B)-1,1)' });
  edit(wb, (t) => t.replace(/<c:f>Data!\$A\$2:\$A\$5<\/c:f>/, '<c:f>[0]!Regions</c:f>').replace(/<c:f>Data!\$B\$2:\$B\$5<\/c:f>/, '<c:f>[0]!Sales</c:f>'));
  assert.match(wb.pkg.text(part(wb)), /\[0\]!Sales/);
  const s = readCharts(wb, 0)[0].series[0];
  assert.deepEqual(s.values, [120, 95, 140, 60, 75, 30]);
  assert.deepEqual(s.cats, ['North', 'South', 'East', 'West', 'Central', 'Coast']);
  // (A name that isn't a range, and one not defined: the cache, as before.)
  defineName(wb, { name: 'Five', refersTo: '=5' });
  edit(wb, (t) => t.replace('<c:f>[0]!Sales</c:f>', '<c:f>[0]!Five</c:f>'));
  assert.deepEqual(readCharts(wb, 0)[0].series[0].values, [120, 95, 140, 60]);
  edit(wb, (t) => t.replace('<c:f>[0]!Five</c:f>', '<c:f>[0]!Nowhere</c:f>'));
  assert.deepEqual(readCharts(wb, 0)[0].series[0].values, [120, 95, 140, 60]);
});

test('a series\' number format, for an axis linked to its source, is its first cell\'s', () => {
  const wb = book();
  wb.setStyles(0, [{ r: 1, c: 1, s: wb.styleWith(wb.sheet(0).cells.get(1).get(1).s || 0, { numFmt: '"$"#,##0' }) }]);
  assert.equal(readCharts(wb, 0)[0].series[0].code, '"$"#,##0');
});

test('the category axis in reverse order, and its labels\' own turn', () => {
  const wb = book();
  let c = readCharts(wb, 0)[0];
  assert.equal(c.catReversed, false);
  assert.equal(c.catRotation, null);
  edit(wb, (t) => t.replace(/(<c:catAx>[\s\S]*?<c:orientation val=")minMax(")/, '$1maxMin$2'));
  c = readCharts(wb, 0)[0];
  assert.equal(c.catReversed, true);
  // (rot -60000000 is Excel's automatic turn; -2700000, 45 degrees up.)
  edit(wb, (t) => t.replace(/(<c:catAx>[\s\S]*?<a:bodyPr) rot="[-0-9]+"/, '$1').replace(/(<c:catAx>[\s\S]*?<a:bodyPr)/, '$1 rot="-2700000"'));
  assert.equal(readCharts(wb, 0)[0].catRotation, -45);
  edit(wb, (t) => t.replace(/(<c:catAx>[\s\S]*?<a:bodyPr) rot="-2700000"/, '$1 rot="-60000000"'));
  assert.equal(readCharts(wb, 0)[0].catRotation, null);
});

test('an axis\'s own major unit with automatic ends: the ends go out to whole units of it, as Excel\'s do', () => {
  // (Excel's axis over the dashboard's stacks of -$390,000 to $970,000 by its own $250,000: -$500,000 to $1,250,000.)
  assert.deepEqual(autoScale(-389_947, 970_183, 250_000), { min: -500_000, max: 1_250_000, major: 250_000 });
  assert.deepEqual(autoScale(-389_947, 970_183), { min: -600_000, max: 1_200_000, major: 200_000 });
});

test('a formula written with = in front, as some writers put it, is read as Excel reads it, without the =', () => {
  assert.equal(makeCell('n', null, 0, '=SUM(G4:G19)').f, 'SUM(G4:G19)');
  assert.equal(makeCell('n', 3, 0, 'SUM(G4:G19)').f, 'SUM(G4:G19)');
  assert.equal(makeCell('n', 3, 0, '').f, '');
  assert.equal(makeCell('n', 3, 0, null).f, null);
});
