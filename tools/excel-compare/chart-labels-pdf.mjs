// Excel's PDF of the category label cases (excel-chart-labels.ps1: one sheet a page, in the order of its cases) taken
// down to what chartlabels.test.js compares, kept beside the chart parts in its JSON: each chart's plot (its
// gridlines), the category axis line, and where North (a column chart's: its baseline; a bar chart's: its right end)
// is drawn, as offsets in pixels from the chart's top left.
// usage: node tools/excel-compare/cells.cjs <pdfDir> <textDir>; node tools/excel-compare/shapes.cjs <pdfDir> <shapeDir>;
//        node tools/excel-compare/chart-labels-pdf.mjs <excel.json> <text.json> <shapes.json>
import fs from 'node:fs';

const [casesFile, textFile, shapesFile] = process.argv.slice(2);
const cases = JSON.parse(fs.readFileSync(casesFile, 'utf8').replace(new RegExp(`^${String.fromCharCode(0xfeff)}`), ''));
const text = JSON.parse(fs.readFileSync(textFile, 'utf8'));
const shapes = JSON.parse(fs.readFileSync(shapesFile, 'utf8'));
const r1 = (v) => Math.round(v * 10) / 10;

const pdf = {};
let frame = null;
Object.keys(cases.charts).forEach((name, i) => {
  const page = i + 1;
  const s = shapes.filter((x) => x[1] === page);
  const area = s.filter((x) => x[0] === 'fill').sort((a, b) => b[5] * b[6] - a[5] * a[6])[0];
  const [fx, fy, fw, fh] = area.slice(3);
  frame = { w: r1(fw), h: r1(fh) };
  const bar = /<c:barDir val="bar"\/>/.test(cases.charts[name]);
  const grid = s.filter((x) => x[0] === 'line' && x[2] === '#d9d9d9' && x[3] > fx + 1 && x[3] < fx + fw - 1 && x[4] > fy + 1 && x[4] < fy + fh - 1);
  const across = (g) => (bar ? [g[3], g[5]] : [g[4], g[6]]);
  const ends = grid.flatMap((g) => (bar ? [g[4], g[6]] : [g[3], g[5]]));
  const at = grid.map((g) => across(g)[0]);
  const plot = bar ? { left: r1(Math.min(...at) - fx), right: r1(Math.max(...at) - fx), top: r1(Math.min(...ends) - fy), bottom: r1(Math.max(...ends) - fy) }
    : { left: r1(Math.min(...ends) - fx), right: r1(Math.max(...ends) - fx), top: r1(Math.min(...at) - fy), bottom: r1(Math.max(...at) - fy) };
  // (The category axis line: the gridline drawn last, over the others, in the PDF.)
  const line = r1(across(grid.at(-1))[0] - (bar ? fx : fy));
  const north = text.find((x) => x[1] === page && x[0] === 'North' && x[2] > fx && x[2] < fx + fw);
  pdf[name] = { plot, line, north: bar ? { right: r1(north[2] + north[4] - fx) } : { y: r1(north[3] - fy) } };
});
cases.frame = frame;
cases.pdf = pdf;
fs.writeFileSync(casesFile, `${JSON.stringify(cases, null, 2)}\n`);
console.log(JSON.stringify(pdf, null, 1));
