// Ready signals: whenSettled() waits for the fonts a workbook asks for (an open-metric-fonts twin served late here)
// and the grid drawn after them, and the editor's element gets an `oxe-settled` event when it settles.
// Run after `npm run build`: node test/settled.mjs
import fs from 'node:fs';
import { openDemo, checker } from './browser.mjs';
import { unzipSync, zipSync, strToU8, strFromU8 } from 'fflate';

const t = checker();
// (basic.xlsx with its fonts named Aptos Narrow, which browsers don't have: drawn in its twin once that arrives.)
const files = unzipSync(new Uint8Array(fs.readFileSync('test/fixtures/basic.xlsx')));
files['xl/styles.xml'] = strToU8(strFromU8(files['xl/styles.xml']).replace(/<name val="Calibri"\/>/g, '<name val="Aptos Narrow"/>').replace(/<scheme val="minor"\/>/g, ''));
fs.mkdirSync('test/out', { recursive: true });
fs.writeFileSync('test/out/settled.xlsx', zipSync(files));
// (The twin's files answered 800 ms late, as from a site farther away; a tiny stand-in body, for the timing only.)
const stand = fs.readFileSync('node_modules/pdfjs-dist/standard_fonts/LiberationSans-Regular.ttf');
const route = ['**/fonts/omf/**', async (r) => { await new Promise((res) => setTimeout(res, 800)); r.fulfill({ status: 200, contentType: 'font/ttf', body: stand }); }];

const { page, errors, close } = await openDemo({ query: '?fonts', route });
await page.evaluate(() => {
  window.settledEvents = 0;
  document.addEventListener('oxe-settled', () => { window.settledEvents++; });
});
await page.setInputFiles('input[type=file]', 'test/out/settled.xlsx');
await page.waitForFunction(() => window.oxe.fileName === 'settled.xlsx');
const atOpen = await page.evaluate(() => [...document.fonts].filter((f) => /Aptos Narrow/.test(f.family)).map((f) => f.status));
const after = await page.evaluate(async () => {
  const started = performance.now();
  await window.oxe.whenSettled();
  return { ms: Math.round(performance.now() - started), status: document.fonts.status, twin: [...document.fonts].filter((f) => /Aptos Narrow/.test(f.family) && f.status === 'loaded').length };
});
t.check(atOpen.includes('loading') || atOpen.includes('unloaded'), 'just opened: the twin not loaded yet', JSON.stringify(atOpen));
t.check(after.status === 'loaded' && after.twin > 0 && after.ms >= 400, `whenSettled() resolves once the twin has loaded (${after.ms} ms)`, JSON.stringify(after));
await page.waitForFunction(() => window.settledEvents > 0, null, { timeout: 5000 }).catch(() => {});
t.check(await page.evaluate(() => window.settledEvents) >= 1, 'the editor’s element got oxe-settled');
const again = await page.evaluate(async () => { const s = performance.now(); await window.oxe.whenSettled(); return performance.now() - s; });
t.check(again < 400, `settled already: whenSettled() resolves at once (${Math.round(again)} ms)`);
t.check(!errors.length, 'no page errors', errors.join('\n     '));
await close();
console.log(t.failed ? `${t.failed} failed` : 'all passed');
process.exit(t.failed ? 1 : 0);
