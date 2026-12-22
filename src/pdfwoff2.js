// For exportPdf (pdfomf.js): a WOFF2 font file as a TrueType one. The twins are served as WOFF2 only, and a PDF can't
// hold that: its fonts are TrueType (or CFF) files. fontkit reads a WOFF2 file's tables and outlines but can't write
// them back: its subsetter copies glyphs from a `glyf` table as stored, and WOFF2 stores that table in a form of its
// own, so a twin embedded as it was drew its text blank (rendered with pdf.js: no ink on the page, the text still
// there to copy). So the file is rebuilt here: every table as fontkit unpacked it, and `glyf` and `loca` written again
// from the outlines it decoded, each glyph a simple one (a glyph made of other glyphs is written as its own outline).
// pdf-lib then embeds and subsets the result like any TrueType file. From open-pptx-editor's pdfwoff2.js, where the
// fault was found.
//
// This reads fontkit's WOFF2 reader from the inside (`_decompress`, `directory.tables`, `stream.buffer`,
// `_getContours`): it is written for @pdf-lib/fontkit 1.1, and returns null, never a wrong font, when what it finds
// isn't what it expects. test/pdfwoff2.test.js rebuilds a twin and reads it back.

/** The most glyphs and points rebuilt: past these the file isn't one of the twins' per-alphabet files. */
const MAX_GLYPHS = 20000;
const MAX_POINTS = 4000;
/** The most bytes of outlines: the bundle's largest file, of 2454, makes a font of 3.8 MB. (The two limits above alone
 *  let a crafted file ask for 400 MB.) */
const MAX_OUTLINES = 32 * 1024 * 1024;

const tagOf = (s) => [...s].map((c) => c.charCodeAt(0));

/** Whether `bytes` are a WOFF2 file (its signature, "wOF2"). */
export const isWoff2 = (bytes) => bytes?.length > 4 && bytes[0] === 0x77 && bytes[1] === 0x4f && bytes[2] === 0x46 && bytes[3] === 0x32;

/** One glyph as a simple `glyf` entry, from its contours ([[{ x, y, onCurve }]]); empty for a glyph with no outline. */
function simpleGlyph(contours) {
  const points = contours.flat();
  if (!points.length) return new Uint8Array(0);
  const xs = points.map((p) => Math.round(p.x));
  const ys = points.map((p) => Math.round(p.y));
  const size = 10 + 2 * contours.length + 2 + points.length * 5;
  const out = new Uint8Array((size + 3) & ~3);
  const dv = new DataView(out.buffer);
  dv.setInt16(0, contours.length);
  dv.setInt16(2, Math.min(...xs)); dv.setInt16(4, Math.min(...ys)); dv.setInt16(6, Math.max(...xs)); dv.setInt16(8, Math.max(...ys));
  let at = 10;
  let end = -1;
  for (const c of contours) { end += c.length; dv.setUint16(at, end); at += 2; }
  dv.setUint16(at, 0); at += 2; // no instructions
  for (const p of points) out[at++] = p.onCurve ? 1 : 0;
  let last = 0;
  for (const x of xs) { dv.setInt16(at, x - last); at += 2; last = x; }
  last = 0;
  for (const y of ys) { dv.setInt16(at, y - last); at += 2; last = y; }
  return out;
}

function checksum(bytes) {
  let sum = 0;
  const dv = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let i = 0; i + 4 <= bytes.length; i += 4) sum = (sum + dv.getUint32(i)) >>> 0;
  return sum;
}

/**
 * A WOFF2 file's bytes as a TrueType file's (Uint8Array), or null when it can't be done: not a WOFF2 file with
 * TrueType outlines, or one whose tables are packed in a way this doesn't read.
 */
export function woff2ToTtf(fontkit, bytes) {
  try {
    if (!(bytes?.length > 48) || !isWoff2(bytes)) return null;
    const font = fontkit.create(bytes);
    const entries = font?.directory?.tables;
    if (!entries || typeof font._decompress !== 'function' || !entries.glyf || !entries.loca || !entries.head || !entries.maxp) return null;
    font._decompress();
    const data = font.stream?.buffer;
    if (!data?.length) return null;
    const count = font.numGlyphs;
    if (!(count > 0) || count > MAX_GLYPHS) return null;
    const tables = new Map();
    for (const [tag, e] of Object.entries(entries)) {
      if (tag === 'glyf' || tag === 'loca' || tag === 'DSIG' || tag.length !== 4) continue;
      // (Only the outlines are read in their packed form: any other table packed so is not rebuilt.)
      if (e.transformed || !(e.offset + e.length <= data.length)) return null;
      tables.set(tag, Uint8Array.from(data.subarray(e.offset, e.offset + e.length)));
    }
    // The outlines, each glyph a simple one.
    const glyphs = [];
    let [maxPoints, maxContours, total] = [0, 0, 0];
    for (let gid = 0; gid < count; gid++) {
      const contours = (font.getGlyph(gid)._getContours?.() || []).filter((c) => c.length);
      const points = contours.reduce((n, c) => n + c.length, 0);
      if (points > MAX_POINTS) return null;
      maxPoints = Math.max(maxPoints, points);
      maxContours = Math.max(maxContours, contours.length);
      const g = simpleGlyph(contours);
      glyphs.push(g);
      total += g.length;
      if (total > MAX_OUTLINES) return null;
    }
    const glyf = new Uint8Array(total);
    const loca = new Uint8Array(4 * (count + 1));
    const lv = new DataView(loca.buffer);
    let at = 0;
    glyphs.forEach((g, i) => { lv.setUint32(4 * i, at); glyf.set(g, at); at += g.length; });
    lv.setUint32(4 * count, at);
    tables.set('glyf', glyf);
    tables.set('loca', loca);
    // (Offsets to glyphs are long ones now; and no glyph is made of others.)
    const head = tables.get('head');
    const maxp = tables.get('maxp');
    if (head.length < 54 || maxp.length < 32) return null;
    new DataView(head.buffer).setUint32(8, 0);
    new DataView(head.buffer).setInt16(50, 1);
    const mv = new DataView(maxp.buffer);
    mv.setUint16(6, Math.max(mv.getUint16(6), maxPoints));
    mv.setUint16(8, Math.max(mv.getUint16(8), maxContours));
    // The file: its header, the tables' directory in the order of their names, then the tables.
    const tags = [...tables.keys()].sort();
    const n = tags.length;
    const pow = 2 ** Math.floor(Math.log2(n));
    const size = 12 + 16 * n + tags.reduce((s, t) => s + ((tables.get(t).length + 3) & ~3), 0);
    const out = new Uint8Array(size);
    const dv = new DataView(out.buffer);
    dv.setUint32(0, 0x00010000);
    dv.setUint16(4, n); dv.setUint16(6, pow * 16); dv.setUint16(8, Math.log2(pow)); dv.setUint16(10, n * 16 - pow * 16);
    let pos = 12 + 16 * n;
    tags.forEach((tag, i) => {
      const t = tables.get(tag);
      const padded = new Uint8Array((t.length + 3) & ~3);
      padded.set(t);
      const r = 12 + 16 * i;
      out.set(tagOf(tag), r);
      dv.setUint32(r + 4, checksum(padded)); dv.setUint32(r + 8, pos); dv.setUint32(r + 12, t.length);
      out.set(padded, pos);
      pos += padded.length;
    });
    return out;
  } catch { return null; }
}
