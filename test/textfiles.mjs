// Browser suite: other countries' settings, the Text Import box and the Save As box in the demo page. A German locale
// set: numbers and dates shown and typed in it, formulas with semicolons; a semicolon .txt opened through the Text
// Import box with a date column chosen; Data > From Text/CSV putting a fixed-width file at the active cell, one undo
// step; Save As giving a semicolon CSV of the sheet shown (with the active-sheet note) and an .xlsx.
import fs from 'node:fs';
import path from 'node:path';
import { createRequire } from 'node:module';
import { editingPage } from './editing-kit.mjs';

const { page, check, outDir, finish, shown, value, clickCell, ribbon } = await editingPage();
const at = (name, text) => { const p = path.join(outDir, name); fs.writeFileSync(p, text); return p; };
const box = 'dialog.oxe-textimport-box';
await page.addScriptTag({ path: createRequire(import.meta.url).resolve('axe-core/axe.min.js') });
/** axe-core's WCAG 2.1 A and AA rules on the page as it is (a box open). */
const axe = async () => (await page.evaluate(() => window.axe.run(document, { runOnly: { type: 'tag', values: ['wcag2a', 'wcag2aa', 'wcag21a', 'wcag21aa'] } }))).violations.map((v) => `${v.id}: ${v.nodes.slice(0, 2).map((n) => n.target.join(' ')).join(', ')}`);

// (A German locale, as the `locale` option or setLocale gives it.)
const tag = await page.evaluate(() => window.oxe.setLocale('de-DE').tag);
check(tag === 'de-DE' && await page.evaluate(() => window.oxe.locale.listSep) === ';', "setLocale('de-DE'): the page's locale, ; as its list separator");

// A semicolon file through the Text Import box (the demo sends a .txt there).
await page.setInputFiles('input[type=file]', at('locale-de.txt', 'item;amount;when\r\nalpha;1.234,5;05.03.2024\r\nbeta;-2,25;13.12.2023\r\n'));
await page.waitForSelector(box);
const guessed = await page.evaluate((b) => {
  const d = document.querySelector(b);
  const checked = [...d.querySelectorAll('.oxe-textimport-delims input[type=checkbox]')].filter((x) => x.checked).map((x) => x.nextSibling.textContent);
  return { checked, cols: d.querySelectorAll('.oxe-textimport-preview thead select').length, decimal: d.querySelectorAll('.oxe-textimport-top input')[0].value, first: d.querySelector('.oxe-textimport-preview tbody td')?.textContent };
}, box);
const importIssues = await axe();
check(!importIssues.length, 'the Text Import box: no axe violations', importIssues.join(String.fromCharCode(10) + '     '));
check(guessed.checked.join() === 'Semicolon' && guessed.cols === 3 && guessed.decimal === ',' && guessed.first === 'item',
  'Text Import: the semicolon detected, three columns previewed, the locale\'s decimal comma', JSON.stringify(guessed));
await page.selectOption(`${box} .oxe-textimport-preview thead th:nth-child(3) select`, 'DMY');
await page.click(`${box} button:text-is("Import")`);
await page.waitForFunction(() => window.oxe.fileName === 'locale-de.txt' && !document.querySelector('dialog[open]'));
await clickCell(1, 2);
const bar = () => page.evaluate(() => document.querySelector('.oxe-bar [aria-label="Formula bar"]')?.value);
const imported = { b2: await value('B2'), c2: await value('C2'), c3: await value('C3'), b2Shown: await shown(1, 1), c2Bar: await bar(), b3Shown: await shown(2, 1) };
check(imported.b2 === 1234.5 && imported.c2 === 45356 && imported.c3 === 45273 && imported.b2Shown === '1.234,50' && imported.c2Bar === '05.03.2024' && imported.b3Shown === '-2,25',
  'imported: 1.234,5 as 1234.5 shown 1.234,50; the DMY column as dates, dd.mm.yyyy in the formula bar', JSON.stringify(imported));

// Typing in the locale: a decimal comma, a date with dots, a formula with semicolons (kept in the file en-US).
await clickCell(4, 0);
await page.keyboard.type('2,5');
await page.keyboard.press('Enter');
await page.keyboard.type('1.5');
await page.keyboard.press('Enter');
await page.keyboard.type('=ROUND(2,25;1)');
await page.keyboard.press('Enter');
await clickCell(6, 0);
const typed = await page.evaluate(() => {
  const sh = window.oxe.workbook.sheet(window.oxe.sheetIndex);
  // (A day and month typed alone are this year's, as in Excel.)
  const may1 = (Date.UTC(new Date().getFullYear(), 4, 1) - Date.UTC(1899, 11, 30)) / 864e5;
  return { may1, a5: sh.cells.get(4).get(0).v, a6: sh.cells.get(5).get(0).v, f: sh.cells.get(6).get(0).f, bar: document.querySelector('.oxe-bar [aria-label="Formula bar"]')?.value };
});
check(typed.a5 === 2.5 && typed.a6 === typed.may1 && typed.f === 'ROUND(2.25,1)' && typed.bar === '=ROUND(2,25;1)' && await shown(6, 0) === '2,3',
  'typed: 2,5 is 2.5; 1.5 the 1st of May this year; =ROUND(2,25;1) stored ROUND(2.25,1), shown so in the formula bar, its value 2,3', JSON.stringify(typed));

// Back to en-US: the same cells drawn the American way.
await page.evaluate(() => window.oxe.setLocale('en-US'));
check(await shown(1, 1) === '1,234.50' && await shown(1, 2) === '3/5/2024' && await shown(4, 0) === '2.5', "setLocale('en-US'): the sheet drawn again, 1,234.50 and 3/5/2024");

// Data > From Text/CSV: a fixed-width file at the active cell, one step of the undo history.
await clickCell(0, 5);
const chooser = page.waitForEvent('filechooser');
await page.click('.oxe-rtab >> text="Data"');
await ribbon('From Text/CSV');
await (await chooser).setFiles(at('fixed.txt', 'ID    NAME    AMOUNT\r\n00012 Widget    15.25\r\n7     Bolt     -3\r\n'));
await page.waitForSelector(box);
await page.check(`${box} input[type=radio][value=fixed]`);
const fixedShown = await page.evaluate((b) => [...document.querySelectorAll(`${b} .oxe-textimport-preview tbody tr:nth-child(2) td`)].map((x) => x.textContent), box);
await page.selectOption(`${box} .oxe-textimport-preview thead th:nth-child(1) select`, 'text');
await page.click(`${box} button:text-is("Import")`);
await page.waitForFunction(() => !document.querySelector('dialog[open]'));
const placed = { f2: await value('F2'), g2: await value('G2'), h2: await value('H2'), h3: await value('H3') };
check(fixedShown.join('|') === '00012|Widget|15.25' && placed.f2 === '00012' && placed.g2 === 'Widget' && placed.h2 === 15.25 && placed.h3 === -3,
  'From Text/CSV: fixed width with the breaks guessed, the first column as Text (00012 kept), put at F1', JSON.stringify({ fixedShown, placed }));
await page.keyboard.press('Control+z');
check(await value('F2') === null && await value('H3') === null, 'From Text/CSV undone in one step');

// Save As: a semicolon CSV of the sheet shown; then an .xlsx, the workbook going by its new name.
await page.evaluate(() => window.oxe.insertSheet({ after: true }));
await page.evaluate(() => window.oxe.showSheet(0));
await page.focus('.oxe-grid');
await page.keyboard.press('F12');
await page.waitForSelector('dialog.oxe-saveas-box');
await page.fill('dialog.oxe-saveas-box .oxe-saveas-name', 'report');
await page.selectOption('dialog.oxe-saveas-box select >> nth=0', 'csv');
const note = await page.textContent('dialog.oxe-saveas-box .oxe-saveas-note');
const saveIssues = await axe();
check(!saveIssues.length, 'the Save As box: no axe violations', saveIssues.join(String.fromCharCode(10) + '     '));
await page.selectOption('dialog.oxe-saveas-box select >> nth=1', ';');
const dl = page.waitForEvent('download');
await page.click('dialog.oxe-saveas-box button:text-is("Save")');
const csv = await dl;
const csvText = fs.readFileSync(await csv.path(), 'utf8');
check(csv.suggestedFilename() === 'report.csv' && /active sheet, locale-de, is saved/.test(note) && csvText.startsWith(String.fromCharCode(0xfeff) + 'item;amount;when')
  && csvText.includes('\r\nalpha;"1,234.50";3/5/2024'),
  'Save As CSV: report.csv, ; between fields (a comma still quoted, as Excel quotes one in a tab-delimited file), the active-sheet note, CSV UTF-8', JSON.stringify({ name: csv.suggestedFilename(), note, start: csvText.slice(0, 60) }));
const saved = await page.evaluate(async () => {
  const out = await window.oxe.saveAs({ fileName: 'report.xlsx', type: 'xlsx' });
  return { name: out.fileName, pk: out.bytes[0] === 0x50 && out.bytes[1] === 0x4b, now: window.oxe.fileName };
});
check(saved.name === 'report.xlsx' && saved.pk && saved.now === 'report.xlsx', 'Save As .xlsx: a workbook package, the editor now on report.xlsx', JSON.stringify(saved));

// Save As turned off (features.saveAs): F12 opens no box and is left to the browser (its default not stopped). A
// read-only editor with no onSave (a viewer, as this demo has none) has it off already, unless saveAs: true.
const f12 = async () => {
  await page.focus('.oxe-grid');
  const stopped = await page.evaluate(() => new Promise((done) => {
    const grid = document.querySelector('.oxe-grid');
    // (Read after the grid's own listener: a listener on the window in the bubbling phase runs last.)
    const after = (e) => { window.removeEventListener('keydown', after); done(e.defaultPrevented); };
    window.addEventListener('keydown', after);
    grid.dispatchEvent(new KeyboardEvent('keydown', { key: 'F12', code: 'F12', bubbles: true, cancelable: true }));
  }));
  await page.waitForTimeout(100);
  const box = await page.$('dialog.oxe-saveas-box[open]');
  if (box) await page.keyboard.press('Escape');
  return { box: !!box, stopped };
};
await page.evaluate(() => window.oxe.setFeatures({ saveAs: false }));
const off = await f12();
await page.evaluate(() => { window.oxe.setFeatures({ saveAs: undefined }); window.oxe.setReadOnly(true); });
const viewer = await f12();
await page.evaluate(() => window.oxe.setFeatures({ saveAs: true }));
const forced = await f12();
await page.evaluate(() => { window.oxe.setFeatures({ saveAs: undefined }); window.oxe.setReadOnly(false); });
const back = await f12();
check(!off.box && !off.stopped && !viewer.box && !viewer.stopped && forced.box && forced.stopped && back.box,
  'Save As off: features.saveAs false, or read-only with no onSave, F12 opens nothing and is left to the browser; saveAs: true opens it read-only too',
  JSON.stringify({ off, viewer, forced, back }));

// Save for a host's onSaveFile (savefile.js): no button and Ctrl+S left to the browser without one (the demo has
// none); with one, the button before the tabs, Ctrl+S calling the hook once while a save is pending, the workbook
// marked saved when it resolves, and the message shown and left unsaved when it rejects; read-only, none again.
const ctrlS = (sel) => page.evaluate((sel) => {
  const e = new KeyboardEvent('keydown', { key: 's', code: 'KeyS', ctrlKey: true, bubbles: true, cancelable: true });
  document.querySelector(sel).dispatchEvent(e);
  return e.defaultPrevented;
}, sel);
const plain = await page.evaluate(() => ({ button: !!document.querySelector('.oxe-qsave:not([hidden])') }));
plain.stopped = await ctrlS('.oxe-grid');
check(!plain.button && !plain.stopped, 'Save without onSaveFile: no Save button, Ctrl+S left to the browser', JSON.stringify(plain));

await page.evaluate(() => {
  const host = document.createElement('div');
  host.id = 'save-host';
  host.style.cssText = 'position:fixed;left:0;top:0;width:900px;height:500px;z-index:50;background:#fff';
  document.body.append(host);
  window.saveCalls = [];
  window.saveEd = window.mountXlsxEditor(host, {
    bytes: window.oxe.save(), fileName: 'report.xlsx',
    onSaveFile: (bytes, fileName) => new Promise((resolve, reject) => { window.saveCalls.push({ fileName, pk: bytes[0] === 0x50 && bytes[1] === 0x4b, resolve, reject }); }),
  });
});
const grid2 = '#save-host .oxe-grid';
const first = await page.evaluate(() => {
  const b = document.querySelector('#save-host .oxe-qsave');
  const clean = window.saveEd.dirty;
  window.saveEd.enter('A1', 'changed');
  return { shown: !!b && !b.hidden, clean, dirty: window.saveEd.dirty };
});
const pressed = [await ctrlS(grid2), await ctrlS(grid2)];
const pending = await page.evaluate(() => ({ calls: window.saveCalls.length, name: window.saveCalls[0]?.fileName, pk: window.saveCalls[0]?.pk,
  disabled: document.querySelector('#save-host .oxe-qsave').disabled }));
await page.evaluate(() => window.saveCalls[0].resolve());
await page.waitForFunction(() => !document.querySelector('#save-host .oxe-qsave').disabled);
const resolved = await page.evaluate(() => ({ dirty: window.saveEd.dirty }));
check(first.shown && !first.clean && first.dirty && pressed.every(Boolean) && pending.calls === 1 && pending.name === 'report.xlsx' && pending.pk && pending.disabled && !resolved.dirty,
  'Save with onSaveFile: the button shown, Ctrl+S calls the hook once while it is pending (the button disabled), the workbook saved when it resolves',
  JSON.stringify({ first, pressed, pending, resolved }));

const failed = await page.evaluate(async () => {
  window.saveEd.enter('A2', 'again');
  const run = window.saveEd.requestSave();
  const saving = window.saveEd.saving;
  window.saveCalls[1].reject(new Error('The server is not answering'));
  const err = await run.then(() => null, (e) => e.message);
  await new Promise((r) => setTimeout(r, 50));
  const msg = document.querySelector('#save-host dialog[open] .oxe-dialog-text')?.textContent;
  document.querySelector('#save-host dialog[open] .oxe-dialog-buttons button').click();
  return { saving, err, msg, dirty: window.saveEd.dirty, after: window.saveEd.saving };
});
await page.evaluate(() => window.saveEd.setFeatures({ save: false }));
const featOff = await page.evaluate(async () => ({ button: !document.querySelector('#save-host .oxe-qsave').hidden, request: await window.saveEd.requestSave() }));
featOff.stopped = await ctrlS(grid2);
await page.evaluate(() => { window.saveEd.setFeatures({ save: undefined }); window.saveEd.setReadOnly(true); });
const ro = await page.evaluate(async () => ({ button: !document.querySelector('#save-host .oxe-qsave').hidden, request: await window.saveEd.requestSave() }));
ro.stopped = await ctrlS(grid2);
await page.evaluate(() => { window.saveEd.destroy(); document.getElementById('save-host').remove(); });
check(failed.saving && failed.err === 'The server is not answering' && failed.msg === "Couldn't save report.xlsx: The server is not answering. Your changes are still here; try Save again."
  && failed.dirty && !failed.after && !ro.button && !ro.stopped && ro.request === false && !featOff.button && !featOff.stopped && featOff.request === false,
  'Save rejected: requestSave rejects with its error, the message shown, the workbook left unsaved; read-only or features.save false, no Save button, Ctrl+S left to the browser, requestSave false',
  JSON.stringify({ failed, ro, featOff }));

await finish();
