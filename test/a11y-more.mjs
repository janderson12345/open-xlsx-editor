// More accessibility checks on the rendered editor, for what axe doesn't measure (test/a11y.mjs runs axe):
// 1. A pattern scan of every control outside the grid, on every ribbon tab: a name that hides the visible label
//    (2.5.3), a target under 24 px (2.5.8), no name, a positive tabindex, a control inside aria-hidden, a broken id
//    reference; and status messages reaching the page's live region (4.1.3).
// 2. 1.4.11 Non-text contrast: ribbon icons (drawn in currentColor) and form-field borders against what's behind
//    them, at least 3:1, light and dark.
// 3. 1.4.10 Reflow / 1.4.4 Resize: at 320 CSS px (1280 at 400%) and 700 px (1400 at 200%), the ribbon stays one row
//    with every group shown or behind its More button, and nothing but the grid (a two-dimensional layout, exempt)
//    scrolls sideways.
// 4. 1.4.12 Text spacing: with WCAG's text-spacing values on the UI, no control's text is cut off.
// Floors make sure the checks still find the controls, so a markup change can't pass by matching nothing.
// Run after `npm run build`: node test/a11y-more.mjs
import { openDemo, openFixture, checker } from './browser.mjs';

const t = checker();
const FLOORS = { controls: 40, tabs: 7, icons: 30, fields: 3 };

/** In the page: the pattern scan over the controls outside the grid's cells that are shown. */
function scan() {
  const out = [];
  const vis = (e) => e.getClientRects().length > 0 && getComputedStyle(e).visibility !== 'hidden';
  const say = (e) => `${e.tagName.toLowerCase()}${e.className && typeof e.className === 'string' ? `.${e.className.split(' ')[0]}` : ''} "${(e.getAttribute('aria-label') || e.title || e.textContent || '').trim().slice(0, 40)}"`;
  const grid = document.querySelector('.oxe-grid');
  const ui = [...document.querySelectorAll('button, [role=button], [role=tab], [role=menuitem], select, input, textarea, a[href]')]
    .filter((e) => vis(e) && !grid?.contains(e) && e.type !== 'file' && e.type !== 'hidden');
  const visibleText = (e) => [...e.childNodes].filter((c) => c.nodeType === 3 || (c.getAttribute?.('aria-hidden') !== 'true' && !c.matches?.('.oxe-ico,.oxe-ctxico,.oxe-caret,svg'))).map((c) => c.textContent).join('').replace(/\s+/g, ' ').trim();
  for (const e of ui) {
    const field = /^(SELECT|INPUT|TEXTAREA)$/.test(e.tagName);
    const label = e.getAttribute('aria-label') || '';
    if (field) {
      if (!label && !e.getAttribute('aria-labelledby') && !e.closest('label') && !(e.id && document.querySelector(`label[for="${e.id}"]`))) out.push(`no label: ${say(e)}`);
    } else if (!label.trim() && !e.getAttribute('aria-labelledby') && !visibleText(e)) out.push(`no name: ${say(e)}`);
    const shown = field ? '' : visibleText(e);
    if (label && shown && /[a-z]{3}/i.test(shown) && !label.toLowerCase().includes(shown.toLowerCase())) out.push(`name hides the label "${shown.slice(0, 30)}": ${say(e)}`);
    const r = e.getBoundingClientRect();
    if (r.width < 24 || r.height < 24) out.push(`target ${Math.round(r.width)}x${Math.round(r.height)}: ${say(e)}`);
    if (e.tabIndex > 0) out.push(`positive tabindex: ${say(e)}`);
    if (e.closest('[aria-hidden=true]')) out.push(`focusable inside aria-hidden: ${say(e)}`);
  }
  for (const e of document.querySelectorAll('[aria-labelledby],[aria-describedby],[aria-controls]')) {
    for (const a of ['aria-labelledby', 'aria-describedby', 'aria-controls']) {
      for (const id of (e.getAttribute(a) || '').split(/\s+/).filter(Boolean)) if (!document.getElementById(id)) out.push(`broken ${a}=${id}: ${say(e)}`);
    }
  }
  return { controls: ui.length, issues: out };
}

/** In the page: icons and field borders on the shown ribbon panel under 3:1 against what's behind them. */
function contrast() {
  const rgb = (c) => { const m = /rgba?\(([\d.]+),? ([\d.]+),? ([\d.]+)(?:,? \/?\s*([\d.]+))?/.exec(c); return m ? [+m[1], +m[2], +m[3], m[4] == null ? 1 : +m[4]] : null; };
  const lum = ([r, g, b]) => { const f = (v) => { v /= 255; return v <= 0.03928 ? v / 12.92 : ((v + 0.055) / 1.055) ** 2.4; }; return 0.2126 * f(r) + 0.7152 * f(g) + 0.0722 * f(b); };
  const ratio = (a, b) => { const [x, y] = [lum(a), lum(b)].sort((p, q) => q - p); return (x + 0.05) / (y + 0.05); };
  const bg = (e) => { for (let n = e; n; n = n.parentElement) { const c = rgb(getComputedStyle(n).backgroundColor); if (c && c[3] > 0.5) return c; } return [255, 255, 255, 1]; };
  const out = { icons: 0, fields: 0, low: [] };
  const panel = document.querySelector('.oxe-panel:not([hidden])');
  for (const svg of panel.querySelectorAll('button .oxe-ico svg')) {
    const b = svg.closest('button');
    // (A colour swatch's bar, Fill and Font Color's, shows the colour picked, not a drawn shape.)
    if (b.disabled || !svg.getClientRects().length || b.closest('.oxe-cut')) continue;
    out.icons++;
    const k = ratio(rgb(getComputedStyle(svg).color), bg(b));
    if (k < 3) out.low.push(`icon ${b.getAttribute('aria-label') || b.title} ${k.toFixed(2)}`);
  }
  // (The ribbon's lists on this tab, and the Name Box and formula bar.)
  for (const f of [...panel.querySelectorAll('select, input:not([type=checkbox]):not([type=radio]):not([type=color])'), ...document.querySelectorAll('.oxe-namebox, .oxe-formula')]) {
    if (!f.getClientRects().length || f.closest('.oxe-cut')) continue;
    out.fields++;
    const cs = getComputedStyle(f);
    const k = ratio(rgb(cs.borderBottomColor) || [0, 0, 0], bg(f.parentElement));
    if (parseFloat(cs.borderBottomWidth) > 0 && k < 3) out.low.push(`field ${f.getAttribute('aria-label') || f.title} border ${k.toFixed(2)}`);
  }
  return out;
}

// What an NVDA run found (docs/ACCESSIBILITY.md): a table's filter opened from the keyboard and its heading saying it has
// one; a chart picked saying what it is, and moved, where to; a picture, its alt text.
{
  const { page, errors, close } = await openDemo({ width: 1400, height: 900 });
  const said = async (key) => {
    await page.evaluate(() => document.querySelector('.oxe-live')?.replaceChildren());
    await page.keyboard.press(key);
    await page.waitForFunction(() => document.querySelector('.oxe-live')?.textContent, null, { timeout: 5000 }).catch(() => {});
    return page.evaluate(() => document.querySelector('.oxe-live')?.textContent || '');
  };
  const at = async (ref) => { await page.evaluate((r) => window.oxe.select(r), ref); await page.focus('.oxe-grid'); await page.waitForTimeout(250); };
  const heading = () => page.evaluate(() => document.getElementById(document.querySelector('.oxe-grid').getAttribute('aria-activedescendant'))?.getAttribute('aria-description') || '');
  await openFixture(page, 'tables.xlsx');
  await at('C2');
  const before = await heading();
  await page.keyboard.press('Alt+ArrowDown');
  const opened = await page.waitForSelector('dialog.oxe-filter-box', { timeout: 5000 }).then(() => true, () => false);
  await page.keyboard.press('Escape');
  await page.waitForFunction(() => !document.querySelector('dialog[open]'));
  const back = await page.evaluate(() => document.activeElement.classList.contains('oxe-grid'));
  await page.evaluate(() => window.oxe.command('filterBy', 2, { values: ['pear'], blank: false }, 'Table1'));
  await at('C2');
  const after = await heading();
  await at('C3');
  t.check(opened && back && before === 'Filter button' && after === 'Filtered, filter button' && await heading() === '', "2.1.1, 4.1.2 a table's filter: Alt+Down opens it from its heading, which says it has one and when it filters", JSON.stringify({ opened, back, before, after }));
  await openFixture(page, 'charts.xlsx');
  await at('A1');
  const first = await said('Control+Alt+5');
  const moved = await said('ArrowRight');
  const edge = [await said('ArrowUp')];
  for (let i = 0; i < 12 && !/edge/.test(edge.at(-1)); i++) edge.push(await said('ArrowUp'));
  t.check(/^Chart 1, (column|bar|line|pie|area|doughnut|scatter) chart.*Selected[.]/i.test(first) && /^Chart 1 moved to [A-Z]+[0-9]+$/.test(moved) && /^At the edge/.test(edge.at(-1)), '1.1.1, 4.1.3 a chart picked says its kind and title; moved, its new cell; at the edge, so', JSON.stringify({ first, moved, edge: edge.at(-1) }));
  await openFixture(page, 'drawings.xlsx');
  await at('A1');
  const objects = [await said('Control+Alt+5'), await said('Tab'), await said('Tab')];
  t.check(objects.every((x) => /, (picture|shape|group)/.test(x)), '1.1.1 a picture or shape picked says what it is, with its alt text', JSON.stringify(objects));
  t.check(!errors.length, 'tables, charts and objects: no page errors', errors.join('; '));
  await close();
}

for (const colorScheme of ['light', 'dark']) {
  const { page, errors, close } = await openDemo({ width: 1400, height: 900, colorScheme });
  await openFixture(page, 'basic.xlsx');
  const tabs = await page.$$eval('.oxe-rtab', (b) => b.filter((x) => !x.hidden).map((x) => x.textContent).filter((x) => x !== 'File'));
  // (Contextual tabs, such as Table Design, are hidden until their object is selected: test/table-tab.mjs.)
  t.check(tabs.length >= FLOORS.tabs, `${colorScheme}: the ribbon's tabs found`, tabs.join(', '));
  // 1 and 2, on every ribbon tab.
  const issues = new Set();
  const low = [];
  let [controls, icons, fields] = [0, 0, 0];
  for (const tab of tabs) {
    await page.click(`.oxe-rtab:text-is("${tab}")`);
    const s = await page.evaluate(scan);
    controls = Math.max(controls, s.controls);
    s.issues.forEach((x) => issues.add(x));
    const c = await page.evaluate(contrast);
    icons += c.icons; fields += c.fields;
    low.push(...c.low.map((x) => `${tab}: ${x}`));
  }
  t.check(controls >= FLOORS.controls, `${colorScheme}: the scan found the controls`, `${controls} on the fullest tab`);
  t.check(!issues.size, `${colorScheme}: every control outside the grid named with its label, 24px or more, in the tab order`, [...issues].join('\n     '));
  t.check(icons >= FLOORS.icons && fields >= FLOORS.fields, `${colorScheme}: 1.4.11 the contrast check found the icons and fields`, `${icons} icons, ${fields} fields`);
  t.check(!low.length, `${colorScheme}: 1.4.11 icons and field borders at least 3:1`, low.join('\n     '));
  // (4.1.3: a status message reaches the page's live region; Ctrl+Alt+5 with no objects on the sheet says so.)
  await page.click('.oxe-rtab:text-is("Home")');
  await page.locator('.oxe-grid').focus();
  await page.keyboard.press('Control+Alt+5');
  // (The grid's own announcement of the cell comes first: wait for this one.)
  const said = await page.waitForFunction(() => /No objects/.test(document.querySelector('body > .oxe-live [role=alert]')?.textContent || '') && document.querySelector('body > .oxe-live [role=alert]').textContent, null, { timeout: 3000 }).then((h) => h.jsonValue()).catch(() => page.evaluate(() => document.querySelector('body > .oxe-live')?.textContent));
  t.check(/No objects/.test(said || ''), `${colorScheme}: 4.1.3 a status message reaches the live region`, said);
  // What an NVDA pass (docs/ACCESSIBILITY.md) found: font keys and Delete said nothing, and the active cell was read in
  // the middle of the ribbon's tabs (named now only while the grid has the focus, and not redrawn by a change of tab).
  const heard = async (key, want) => {
    await page.keyboard.press(key);
    return page.waitForFunction((w) => { const x = document.querySelector('body > .oxe-live [role=alert]')?.textContent || ''; return x.includes(w) && x; }, want, { timeout: 3000 }).then((h) => h.jsonValue()).catch(() => page.evaluate(() => document.querySelector('body > .oxe-live')?.textContent));
  };
  await page.evaluate(() => { window.oxe.select('B3'); document.querySelector('.oxe-grid').focus(); });
  const said2 = [await heard('Control+b', 'Bold on'), await heard('Control+b', 'Bold off'), await heard('Delete', 'Cleared B3'), await heard('Control+z', 'Undone')];
  t.check(/^Bold on\|Bold off\|Cleared B3\|Undone/.test(said2.join('|')), `${colorScheme}: Ctrl+B, Delete and Ctrl+Z announced`, said2.join('|'));
  await page.keyboard.press('F6');
  await page.keyboard.press('ArrowRight');
  await page.waitForTimeout(150);
  const away = await page.evaluate(() => [document.activeElement.getAttribute('role'), document.querySelector('.oxe-grid').hasAttribute('aria-activedescendant')].join());
  t.check(away === 'tab,false', `${colorScheme}: in the ribbon, the grid names no active cell`, away);
  await page.keyboard.press('ArrowLeft');
  const heights = [];
  for (const tab of tabs) {
    await page.click(`.oxe-rtab:text-is("${tab}")`);
    heights.push(await page.evaluate(() => document.querySelector('.oxe-grid').getBoundingClientRect().height));
  }
  t.check(new Set(heights).size === 1, `${colorScheme}: the sheet the same size on every ribbon tab`, heights.join(', '));
  await page.click('.oxe-rtab:text-is("Home")');

  // 3. Reflow and resize.
  for (const width of [320, 700]) {
    await page.setViewportSize({ width, height: 900 });
    await page.waitForTimeout(300);
    const r = await page.evaluate(() => {
      const panel = document.querySelector('.oxe-panel:not([hidden])');
      const more = document.querySelector('.oxe-more');
      const rows = new Set([...panel.children].filter((g) => !g.hidden && !g.classList.contains('oxe-cut')).map((g) => Math.round(g.getBoundingClientRect().top)));
      const wide = [...document.querySelectorAll('body *')].filter((e) => {
        if (e.closest('.oxe-grid')) return false;
        const cs = getComputedStyle(e);
        return /auto|scroll/.test(cs.overflowX) && e.scrollWidth > e.clientWidth + 1;
      }).map((e) => e.className || e.tagName);
      return { rows: rows.size, cut: panel.querySelectorAll('.oxe-cut').length, more: !!more && !more.hidden, page: document.documentElement.scrollWidth > innerWidth + 1, wide };
    });
    t.check(r.rows === 1, `${colorScheme}, ${width}px: the ribbon's groups on one row`, `${r.rows} rows`);
    t.check(!r.cut || r.more, `${colorScheme}, ${width}px: groups that don't fit are behind More`, `${r.cut} cut`);
    t.check(!r.page && !r.wide.length, `${colorScheme}, ${width}px: nothing but the grid scrolls sideways`, r.wide.join(', '));
  }
  await page.setViewportSize({ width: 1400, height: 900 });

  // 4. Text spacing: line height 1.5, paragraph spacing 2em, letter 0.12em, word 0.16em (WCAG 1.4.12's values).
  await page.addStyleTag({ content: '.oxe-ribbon *, .oxe-sheettabs *, .oxe-fbar * { line-height: 1.5 !important; letter-spacing: 0.12em !important; word-spacing: 0.16em !important; } .oxe-ribbon p { margin-bottom: 2em !important; }' });
  await page.waitForTimeout(300);
  const cut = [];
  for (const tab of tabs) {
    await page.click(`.oxe-rtab:text-is("${tab}")`);
    cut.push(...await page.evaluate((tab) => [...document.querySelectorAll('.oxe-panel:not([hidden]) button, .oxe-rtab, .oxe-glabel')].filter((e) => {
      if (!e.getClientRects().length || e.closest('.oxe-cut')) return false;
      const cs = getComputedStyle(e);
      return (/hidden|clip/.test(cs.overflowX + cs.overflowY) || cs.textOverflow === 'ellipsis') && (e.scrollWidth > e.clientWidth + 1 || e.scrollHeight > e.clientHeight + 1);
    }).map((e) => `${tab}: ${e.getAttribute('aria-label') || e.textContent.trim().slice(0, 30)}`), tab));
  }
  t.check(!cut.length, `${colorScheme}: 1.4.12 no control's text cut off with WCAG's text spacing`, cut.join('\n     '));
  t.check(!errors.length, `${colorScheme}: no page errors`, errors.join('\n     '));
  await close();
}
console.log(t.failed ? `${t.failed} failed` : 'all passed');
process.exit(t.failed ? 1 : 0);
