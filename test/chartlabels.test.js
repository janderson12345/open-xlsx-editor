import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import { Workbook } from '../src/ooxml/workbook.js';
import { insertChart } from '../src/ooxml/chartnew.js';
import { chartParts } from '../src/ooxml/chartedit.js';
import { readCharts } from '../src/ooxml/charts.js';
import { parseRange } from '../src/ooxml/refs.js';

// Where a chart's category labels go, drawn here against Excel's PDF of the same charts (excel-chart-labels.ps1 made
// them over COM, a table with values below zero on each sheet; chart-labels-pdf.mjs took the plot, the category axis
// line and North's place from the PDF, kept in test/chartlabels-excel.json with the chart parts Excel saved). Each
// part is read here and drawn at the size Excel printed it, and compared by differences from the case with every
// value above zero, as chartdraw.test.js compares.

class Node {
  constructor(name) { this.name = name; this.attrs = {}; this.kids = []; this.textContent = ''; }
  setAttribute(k, v) { this.attrs[k] = v; }
  append(...n) { this.kids.push(...n); }
  all() { return [this, ...this.kids.flatMap((k) => k.all())]; }
}
globalThis.document ??= { createElementNS: (ns, name) => new Node(name) };
const { chartSvg } = await import('../src/editor/chartview.js');
const excel = JSON.parse(fs.readFileSync('test/chartlabels-excel.json', 'utf8'));

const MIXED = [120, 80, -40, 70, 140, -30, -60, 45];
const TABLES = { below: [-120, -80, -95, -70, -140, -90, -60, -45], above: [120, 80, 95, 70, 140, 90, 60, 45] };
function drawn(name) {
  const wb = Workbook.fromBytes(new Uint8Array(fs.readFileSync('test/fixtures/basic.xlsx')));
  wb.renameSheet(0, name);
  const sheet = wb.sheet(0);
  for (const r of [...sheet.cells.keys()]) for (const c of [...sheet.cells.get(r).keys()]) wb.setCell(0, { r, c }, null);
  const values = TABLES[name] || MIXED;
  [['Region', 'Sales', 'Cost'], ...['North', 'South', 'East', 'West'].map((n, i) => [n, values[2 * i], values[2 * i + 1]])]
    .forEach((row, r) => row.forEach((v, c) => wb.setCell(0, { r, c }, v)));
  insertChart(wb, 0, parseRange('A1:C5'), 'columnClustered', { at: { r: 1, c: 5 } });
  wb.pkg.setText(chartParts(wb, 0)[0].path, excel.charts[name]);
  const chart = readCharts(wb, 0)[0];
  const nodes = chartSvg(chart, { width: excel.frame.w, height: excel.frame.h, theme: wb.theme }).all();
  const n = (k, a) => Number(k.attrs[a]);
  const bar = chart.dir === 'bar';
  const lines = nodes.filter((k) => k.name === 'line' && k.attrs.stroke === '#D9D9D9' && (bar ? n(k, 'x1') === n(k, 'x2') : n(k, 'y1') === n(k, 'y2')));
  const grid = lines.filter((k) => (bar ? n(k, 'y2') - n(k, 'y1') : n(k, 'x2') - n(k, 'x1')) > 100);
  const at = grid.map((g) => n(g, bar ? 'x1' : 'y1'));
  const north = nodes.find((k) => k.name === 'text' && k.textContent === 'North');
  return {
    chart, nodes, n,
    plot: bar ? { left: Math.min(...at), right: Math.max(...at) } : { top: Math.min(...at), bottom: Math.max(...at) },
    // (The category axis line: drawn after the gridlines.)
    line: n(lines.at(-1), bar ? 'x1' : 'y1'),
    north: bar ? n(north, 'x') : n(north, 'y'),
    anchor: north.attrs['text-anchor'],
  };
}
const near = (got, want, what, tol = 2) => assert.ok(Math.abs(got - want) <= tol, `${what}: Excel ${want.toFixed(1)}, here ${got.toFixed(1)}`);

test('the file\'s label place and crossing read: next to the axis, Low, High, and where the category axis crosses', () => {
  assert.deepEqual(['nextTo', 'low', 'high', 'crossesAt', 'below'].map((k) => { const { chart } = drawn(k); return [chart.catLabels, chart.catCross]; }),
    [['nextTo', 'autoZero'], ['low', 'autoZero'], ['high', 'autoZero'], ['nextTo', 50], ['nextTo', 'autoZero']]);
});

test('column charts: the labels next to the axis line where it crosses, the room below kept only when they are below', () => {
  const e = excel.pdf;
  const base = drawn('above');
  for (const name of ['nextTo', 'low', 'high', 'crossesAt', 'below']) {
    const got = drawn(name);
    const want = e[name];
    // (The plot's edges as Excel moves them from a chart with every value above zero.)
    near(got.plot.bottom - base.plot.bottom, want.plot.bottom - e.above.plot.bottom, `${name}: the plot's bottom`);
    near(got.plot.top - base.plot.top, want.plot.top - e.above.plot.top, `${name}: the plot's top`);
    // (The axis line where Excel crosses, as a share of the plot; North's baseline from the edge it is drawn by.)
    const share = (p, v) => (v - p.top) / (p.bottom - p.top);
    near(share(got.plot, got.line), share(want.plot, want.line), `${name}: the axis line in the plot`, 0.01);
    const edge = (y, line, p) => (name === 'high' ? y - p.top : name === 'low' ? y - p.bottom : y - line);
    near(edge(got.north, got.line, got.plot), edge(want.north.y, want.line, want.plot), `${name}: North from its edge`);
  }
  near(base.north - base.plot.bottom, e.above.north.y - e.above.plot.bottom, 'above: North below the plot');
});

test('a column grows from where the category axis crosses: from 50, not from 0', () => {
  const got = drawn('crossesAt');
  const blue = got.nodes.filter((k) => k.name === 'rect' && String(k.attrs.fill).toUpperCase() === '#156082' && got.n(k, 'height') > 20);
  // (South's Sales -40 and North's 120: one runs down from the line, the other up to 120, both from 50.)
  const ends = blue.map((k) => [got.n(k, 'y'), got.n(k, 'y') + got.n(k, 'height')]);
  assert.ok(ends.every(([a, b]) => Math.abs(a - got.line) < 0.01 || Math.abs(b - got.line) < 0.01), JSON.stringify({ line: got.line, ends }));
});

test('bar charts: the labels end left of the axis line where it crosses, or left of the plot for Low', () => {
  const e = excel.pdf;
  for (const name of ['bar', 'barLow']) {
    const got = drawn(name);
    const want = e[name];
    assert.equal(got.anchor, 'end');
    const from = name === 'bar' ? got.line : got.plot.left;
    near(got.north - from, want.north.right - (name === 'bar' ? want.line : want.plot.left), `${name}: North's end from its edge`);
  }
  // (Inside the plot, no room kept on the left for the labels: the plot starts as Excel's does, 22px further left.)
  near(drawn('barLow').plot.left - drawn('bar').plot.left, e.barLow.plot.left - e.bar.plot.left, 'the plot\'s left, Low against next to the axis', 6);
});
