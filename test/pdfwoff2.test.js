import { test } from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import fontkit from '@pdf-lib/fontkit';
import { PDFDocument, PDFDict, PDFName, PDFRawStream, decodePDFRawStream } from 'pdf-lib';
import { woff2ToTtf, isWoff2 } from '../src/pdfwoff2.js';

// A twin's WOFF2 file rebuilt as TrueType for exportPdf (src/pdfwoff2.js). Tamarack, Tahoma's twin, from its npm
// package (@open-metric-fonts/tamarack, a dev dependency, the release the editor is for): embedded as it was, its
// subset in the PDF had no outlines and the text drew blank; rebuilt, the same letters, widths and outlines, and
// outlines in the PDF.
const files = ['tamarack-latin.woff2', 'tamarack-bold-latin.woff2', 'tamarack-latin-ext.woff2'];
const read = (f) => new Uint8Array(fs.readFileSync(`node_modules/@open-metric-fonts/tamarack/files/${f}`));

test('a file that is not a WOFF2 font is not rebuilt', () => {
  assert.equal(woff2ToTtf(fontkit, null), null);
  assert.equal(woff2ToTtf(fontkit, new Uint8Array(10)), null);
  assert.equal(woff2ToTtf(fontkit, new Uint8Array(4096)), null);
  const named = new Uint8Array(4096);
  named.set([0x77, 0x4f, 0x46, 0x32]);
  assert.ok(isWoff2(named));
  assert.equal(woff2ToTtf(fontkit, named), null);
});

test('a twin rebuilt as TrueType has the same letters, widths and outlines', () => {
  for (const file of files) {
    const src = read(file);
    const ttf = woff2ToTtf(fontkit, src);
    assert.ok(ttf, file);
    assert.deepEqual([...ttf.subarray(0, 4)], [0, 1, 0, 0]);
    const [a, b] = [fontkit.create(src), fontkit.create(ttf)];
    assert.equal(b.numGlyphs, a.numGlyphs);
    assert.equal(b.unitsPerEm, a.unitsPerEm);
    for (const cp of a.characterSet) {
      const [x, y] = [a.glyphForCodePoint(cp), b.glyphForCodePoint(cp)];
      assert.equal(y.id, x.id);
      assert.equal(y.advanceWidth, x.advanceWidth);
      assert.equal(y.path.toSVG(), x.path.toSVG(), `${file} U+${cp.toString(16)}`);
    }
  }
});

/** The outlines of the font programs a PDF embeds: how many of their glyphs have a path (none for one that can't be
 *  read as a font at all). */
async function outlinesIn(bytes) {
  const doc = await PDFDocument.load(bytes);
  let drawn = 0;
  for (const [, obj] of doc.context.enumerateIndirectObjects()) {
    const ref = obj instanceof PDFDict ? obj.get(PDFName.of('FontFile2')) : null;
    if (!ref) continue;
    try {
      const font = fontkit.create(decodePDFRawStream(doc.context.lookup(ref, PDFRawStream)).decode());
      for (let g = 1; g < font.numGlyphs; g++) if (font.getGlyph(g).path.commands.length) drawn++;
    } catch { /* not a font fontkit can read: no outlines */ }
  }
  return drawn;
}

test('embedded in a PDF as a subset, the rebuilt twin keeps its outlines; as the WOFF2 file was, it had none', async () => {
  const text = 'Hamburgefonstiv 0123';
  const make = async (bytes) => {
    const pdf = await PDFDocument.create();
    pdf.registerFontkit(fontkit);
    const font = await pdf.embedFont(bytes, { subset: true });
    pdf.addPage([400, 200]).drawText(text, { x: 20, y: 100, size: 28, font });
    return pdf.save();
  };
  const fixed = await outlinesIn(await make(woff2ToTtf(fontkit, read('tamarack-latin.woff2'))));
  // (Each letter of the text its own outline: H a m b u r g e f o n s t i v and 0 1 2 3.)
  assert.equal(fixed, new Set(text.replace(/ /g, '')).size);
  // (As the WOFF2 file was: the subset's glyphs read from bytes that aren't outlines, at most a stray one of 18.)
  assert.ok(await outlinesIn(await make(read('tamarack-latin.woff2'))) <= 1);
});
