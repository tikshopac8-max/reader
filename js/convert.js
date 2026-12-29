// Turns PDF / DOCX / PPTX / photo bytes into one sanitized HTML string per page.
// Needs the globals `mammoth` and `JSZip` (vendor/*.js loaded by the page).
import { sanitize, blocksToHtml } from './html.js';
import { fixThai, needsOcr } from './thai.js';

const GOOGLE_AS_PDF = ['application/vnd.google-apps.document', 'application/vnd.google-apps.presentation'];
const KIND_OF_MIME = {
  'application/pdf': 'pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document': 'docx',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation': 'pptx',
};
const CHUNK = 30, CHUNK_MIN_AT_HEADING = 15;
const EMPTY = '<p>(หน้านี้ไม่มีข้อความ)</p>';
const NEED_KEY = 'ต้องใส่คีย์ Gemini ในหัวข้อ "ตั้งค่า" ที่หน้าคลังเอกสารก่อน จึงจะให้ AI อ่านได้';
// A page that needs AI while no key is set still shows its own text under this note: imperfect text beats nothing.
// Saving a key has AI redo these pages (app.js pump).
const ROUGH_NOTE = 'คำเตือน: ข้อความหน้านี้อาจมีวรรณยุกต์หรือตัวอักษรหายหรือเพี้ยน เพราะยังไม่ได้ใส่คีย์ Gemini ' +
  'ถ้าต้องการให้ถูกต้อง ให้ใส่คีย์ในหัวข้อ "ตั้งค่า" ที่หน้าคลังเอกสาร แล้วระบบจะให้ AI อ่านหน้านี้ใหม่เอง';
export const isRough = html => html.startsWith(`<p>${ROUGH_NOTE}</p>`);

export function kindOf(name, mimeType = '') {
  if (GOOGLE_AS_PDF.includes(mimeType)) return 'pdf'; // Google Docs/Slides are exported as PDF
  const m = name.toLowerCase().match(/\.(pdf|docx|pptx)$/);
  if (!m && (mimeType.startsWith('image/') || /\.(jpe?g|png|webp|gif|bmp|heic|heif)$/i.test(name))) return 'image';
  return m ? m[1] : KIND_OF_MIME[mimeType] || null; // Drive files may have lost their extension
}

export async function openDocument(bytes, kind, { apiKey }) {
  if (!['pdf', 'docx', 'pptx', 'image'].includes(kind)) throw new Error('ไม่รองรับไฟล์ชนิดนี้ (รองรับ PDF, Word .docx, PowerPoint .pptx และรูปภาพ)');
  try {
    if (kind === 'pdf') return await pdfDocument(bytes, apiKey);
    if (kind === 'image') return await photoDocument(bytes, apiKey);
    const { pages, unit } = kind === 'docx' ? await docxPages(bytes) : await pptxPages(bytes);
    if (!pages.length) pages.push(EMPTY);
    return { count: pages.length, unit, canOcr: false, getPage: async i => pages[i] };
  } catch (e) {
    throw readError(e, kind);
  }
}

// What a file that cannot be read means, in words the reader can act on (pdf.js / JSZip speak English)
function readError(e, kind) {
  if (e?.name === 'PasswordException') return new Error('ไฟล์ PDF นี้ตั้งรหัสผ่านไว้ กรุณาเปิดด้วยโปรแกรมอื่นแล้วบันทึกเป็นไฟล์ที่ไม่มีรหัสผ่านก่อน');
  if (kind === 'pdf') return e?.name === 'InvalidPDFException' ? new Error('ไฟล์นี้เสีย หรือไม่ใช่ไฟล์ PDF จริง')
    : new Error('เปิดไฟล์ PDF ไม่ได้: ' + (e?.message || e)); // not the file's fault: say what went wrong
  if (kind === 'image') return new Error('เปิดรูปนี้ไม่ได้ ไฟล์อาจเสีย หรือเบราว์เซอร์นี้ไม่รู้จักรูปชนิดนี้ กรุณาถ่ายใหม่ หรือบันทึกเป็น JPG ก่อน');
  // a password-protected Office file is not a ZIP at all, so it fails the same way as a broken one
  return new Error(`ไฟล์นี้เสีย หรือไม่ใช่ไฟล์ ${kind === 'docx' ? 'Word' : 'PowerPoint'} จริง (ไฟล์ที่ตั้งรหัสผ่านไว้ก็เปิดไม่ได้ ต้องบันทึกเป็นไฟล์ที่ไม่มีรหัสผ่านก่อน)`);
}

// ---------- Word ----------

async function docxPages(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  let xml = await zip.file('word/document.xml').async('string');
  const numbering = await zip.file('word/numbering.xml')?.async('string');
  if (numbering) xml = printListNumbers(xml, numbering, await zip.file('word/styles.xml')?.async('string'));
  // Word records where its own layout broke pages; turn those into real page breaks mammoth can see
  zip.file('word/document.xml', xml.replace(/<w:lastRenderedPageBreak\s*\/>/g, '<w:br w:type="page"/>'));
  const { value } = await mammoth.convertToHtml(
    { arrayBuffer: await zip.generateAsync({ type: 'arraybuffer' }) },
    { styleMap: ["br[type='page'] => hr"], convertImage: mammoth.images.imgElement(() => ({ src: '' })) });

  const t = document.createElement('template');
  t.innerHTML = value;
  liftBreaks(t.content);
  const groups = [[]];
  for (const n of [...t.content.childNodes]) {
    if (n.nodeName === 'HR') groups.push([]); else groups.at(-1).push(n);
  }
  let pages = groups.map(toPage).filter(hasText);
  if (pages.length > 1) return { pages, unit: 'หน้า' };
  pages = chunk(groups.flat()).map(toPage).filter(hasText);
  return { pages, unit: 'ส่วน' };
}

// Numbered paragraphs get the label Word shows ("3.", "3.1", "(๑)", "ก.") as real text, and lose their list
// numbering: mammoth restarts an interrupted list at 1 and cannot print Thai numerals or multi-level labels.
// Bullet lists are left alone, they stay real lists.
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const THAI_LETTERS = 'กขคฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ';
const ROMAN = [[1000, 'm'], [900, 'cm'], [500, 'd'], [400, 'cd'], [100, 'c'], [90, 'xc'], [50, 'l'], [40, 'xl'], [10, 'x'], [9, 'ix'], [5, 'v'], [4, 'iv'], [1, 'i']];
function formatNumber(n, fmt) {
  const letters = abc => abc[(n - 1) % abc.length].repeat(Math.ceil(n / abc.length)); // Word: a … z, aa … zz
  const roman = () => ROMAN.reduce((s, [v, r]) => { while (n >= v) { s += r; n -= v; } return s; }, '');
  switch (fmt) {
    case 'none': return '';
    case 'decimalZero': return String(n).padStart(2, '0');
    case 'thaiNumbers': case 'thaiCounting': return String(n).replace(/\d/g, d => '๐๑๒๓๔๕๖๗๘๙'[d]);
    case 'thaiLetters': return letters(THAI_LETTERS);
    case 'lowerLetter': return letters('abcdefghijklmnopqrstuvwxyz');
    case 'upperLetter': return letters('ABCDEFGHIJKLMNOPQRSTUVWXYZ');
    case 'lowerRoman': return roman();
    case 'upperRoman': return roman().toUpperCase();
    default: return String(n); // decimal and the rare formats
  }
}

function printListNumbers(docXml, numXml, stylesXml) {
  const parse = s => new DOMParser().parseFromString(s, 'application/xml');
  const kids = (el, name) => el ? [...el.children].filter(c => c.localName === name) : [];
  const kid = (el, name) => kids(el, name)[0];
  const val = (el, name) => kid(el, name)?.getAttributeNS(W, 'val') ?? null;
  const readLevel = lvl => ({
    start: +(val(lvl, 'start') ?? 1), fmt: val(lvl, 'numFmt') ?? 'decimal',
    text: val(lvl, 'lvlText') ?? '', suff: val(lvl, 'suff') ?? 'tab',
  });

  const numDoc = parse(numXml);
  const abstract = {};
  for (const a of numDoc.getElementsByTagNameNS(W, 'abstractNum')) {
    abstract[a.getAttributeNS(W, 'abstractNumId')] = Object.fromEntries(kids(a, 'lvl').map(l => [l.getAttributeNS(W, 'ilvl'), readLevel(l)]));
  }
  const nums = {}, counters = {};
  for (const n of numDoc.getElementsByTagNameNS(W, 'num')) {
    const absId = val(n, 'abstractNumId');
    const levels = { ...abstract[absId] };
    const overrides = kids(n, 'lvlOverride');
    for (const o of overrides) {
      const i = o.getAttributeNS(W, 'ilvl');
      if (kid(o, 'lvl')) levels[i] = readLevel(kid(o, 'lvl'));
      if (val(o, 'startOverride') !== null) levels[i] = { ...levels[i], start: +val(o, 'startOverride') };
    }
    // Word continues one list across numbering instances of the same definition, unless one restarts it
    nums[n.getAttributeNS(W, 'numId')] = { levels, key: overrides.length ? 'num' + n.getAttributeNS(W, 'numId') : 'abs' + absId };
  }

  // numbering given by a paragraph style (e.g. numbered headings), following basedOn
  const styles = {};
  if (stylesXml) for (const s of parse(stylesXml).getElementsByTagNameNS(W, 'style')) styles[s.getAttributeNS(W, 'styleId')] = s;
  const styleNumPr = (id, depth = 0) => {
    const s = styles[id];
    if (!s || depth > 10) return null;
    return kid(kid(s, 'pPr'), 'numPr') || styleNumPr(val(s, 'basedOn'), depth + 1);
  };

  const doc = parse(docXml);
  for (const p of [...doc.getElementsByTagNameNS(W, 'p')]) {
    const pPr = kid(p, 'pPr');
    const own = kid(pPr, 'numPr');
    const styleNum = styleNumPr(val(pPr, 'pStyle'));
    const numId = val(own, 'numId') ?? val(styleNum, 'numId');
    const ilvl = +(val(own, 'ilvl') ?? val(styleNum, 'ilvl') ?? 0);
    const num = nums[numId];
    const level = num?.levels[ilvl];
    if (!level || level.fmt === 'bullet') continue;
    const c = counters[num.key] ||= [];
    c[ilvl] = (c[ilvl] ?? level.start - 1) + 1;
    c.length = ilvl + 1; // a deeper level starts again after this one
    const label = level.text.replace(/%(\d)/g, (_, k) => {
      const l = num.levels[k - 1];
      return l ? formatNumber(c[k - 1] ?? l.start, l.fmt) : '';
    });
    // switch the list off for this paragraph (numId 0 = no numbering) and print the label as text
    const props = pPr || p.insertBefore(doc.createElementNS(W, 'w:pPr'), p.firstChild);
    const off = doc.createElementNS(W, 'w:numPr');
    off.appendChild(doc.createElementNS(W, 'w:numId')).setAttributeNS(W, 'w:val', '0');
    if (own) own.replaceWith(off); else if (kid(props, 'pStyle')) kid(props, 'pStyle').after(off); else props.prepend(off);
    if (!label) continue;
    const r = doc.createElementNS(W, 'w:r');
    const t = r.appendChild(doc.createElementNS(W, 'w:t'));
    t.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    t.textContent = label + (level.suff === 'nothing' ? '' : ' ');
    props.after(r);
  }
  return new XMLSerializer().serializeToString(doc);
}

// A page break inside a heading or list item comes out of mammoth nested (<h1><hr>…</h1>), where the page split
// cannot see it: split that block at the break. A table is kept whole on its page, its break moves after it.
function liftBreaks(root) {
  for (const hr of [...root.querySelectorAll('hr')]) {
    let top = hr;
    while (top.parentNode !== root) top = top.parentNode;
    if (top === hr) continue;
    if (hr.closest('table')) { hr.remove(); top.after(hr); continue; }
    const range = top.ownerDocument.createRange(); // everything after the break, to the end of the block
    range.setStartAfter(hr);
    range.setEnd(top, top.childNodes.length);
    const tail = top.cloneNode(false);
    tail.append(range.extractContents()); // partly selected parents (a list item) are split with it
    hr.remove();
    top.after(hr, tail);
    for (const el of [top, tail]) if (!el.textContent.trim() && !el.querySelector('img')) el.remove();
  }
}

function chunk(nodes) {
  const out = [[]];
  for (const n of nodes) {
    if (n.nodeType === Node.TEXT_NODE && !n.data.trim()) continue;
    const cur = out.at(-1);
    const heading = /^H\d$/.test(n.nodeName);
    if (cur.length >= CHUNK || (heading && cur.length >= CHUNK_MIN_AT_HEADING)) out.push([n]); else cur.push(n);
  }
  return out;
}

function toPage(nodes) {
  const box = document.createElement('div');
  for (const n of nodes) {
    if (n.nodeType !== Node.TEXT_NODE) { box.append(n); continue; }
    if (!n.data.trim()) continue;
    const p = document.createElement('p'); // text left loose when a page break split a paragraph
    p.append(n);
    box.append(p);
  }
  return sanitize(box.innerHTML);
}

const hasText = html => html.replace(/<[^>]*>/g, '').trim() !== '';

// ---------- PowerPoint ----------

const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const kids = (el, name) => [...el.children].filter(c => c.localName === name);
const all = (el, name) => [...el.getElementsByTagNameNS('*', name)];

async function pptxPages(bytes) {
  const zip = await JSZip.loadAsync(bytes);
  const xml = async path => new DOMParser().parseFromString(await zip.file(path).async('string'), 'application/xml');
  const pres = await xml('ppt/presentation.xml');
  const rels = all(await xml('ppt/_rels/presentation.xml.rels'), 'Relationship');
  const pages = [];
  for (const sld of all(pres, 'sldId')) {
    const target = rels.find(r => r.getAttribute('Id') === sld.getAttributeNS(REL_NS, 'id'))?.getAttribute('Target');
    if (!target) continue;
    const path = target.startsWith('/') ? target.slice(1) : 'ppt/' + target.replace(/^\.\//, '');
    const tree = all(await xml(path), 'spTree')[0];
    const blocks = [];
    if (tree) slideBlocks(tree, blocks);
    pages.push(blocksToHtml(blocks) || EMPTY);
  }
  return { pages, unit: 'สไลด์' };
}

// Shapes in spTree order = PowerPoint's own reading order
function slideBlocks(parent, out) {
  for (const el of parent.children) {
    const name = el.localName;
    if (name === 'grpSp') slideBlocks(el, out);
    else if (name === 'AlternateContent') { // newer shapes: the modern version, or the old one if that says nothing
      const before = out.length;
      const [choice] = kids(el, 'Choice'), [fallback] = kids(el, 'Fallback');
      if (choice) slideBlocks(choice, out);
      if (out.length === before && fallback) slideBlocks(fallback, out);
    } else if (name === 'sp') {
      const type = all(el, 'ph')[0]?.getAttribute('type');
      const heading = type === 'title' || type === 'ctrTitle';
      for (const p of all(el, 'p')) out.push({ type: heading ? 'heading' : 'paragraph', text: paraText(p) });
    } else if (name === 'graphicFrame') {
      const tbl = all(el, 'tbl')[0];
      if (tbl) out.push({ type: 'table', rows: kids(tbl, 'tr').map(tr => kids(tr, 'tc')
        .filter(tc => !tc.hasAttribute('hMerge') && !tc.hasAttribute('vMerge'))
        .map(tc => ({ text: all(tc, 'p').map(paraText).join(' ').trim(),
          colspan: +tc.getAttribute('gridSpan') || 1, rowspan: +tc.getAttribute('rowSpan') || 1 }))) });
    } else if (name === 'pic') {
      const alt = (all(el, 'cNvPr')[0]?.getAttribute('descr') || '').trim();
      out.push({ type: 'paragraph', text: alt ? `[รูปภาพ: ${alt}]` : '[รูปภาพ]' });
    }
  }
}

function paraText(p) {
  let s = '';
  for (const c of p.children) {
    if (c.localName === 'br') s += ' ';
    else if (c.localName === 'r' || c.localName === 'fld') s += all(c, 't').map(t => t.textContent).join('');
  }
  return s;
}

// ---------- PDF ----------

let pdfjs;
async function loadPdfjs() {
  if (!pdfjs) {
    pdfjs = await import('../vendor/pdf.min.mjs');
    pdfjs.GlobalWorkerOptions.workerSrc = new URL('../vendor/pdf.worker.min.mjs', import.meta.url).href;
  }
  return pdfjs;
}

async function pdfDocument(bytes, apiKey) {
  const lib = await loadPdfjs();
  const task = lib.getDocument({ data: new Uint8Array(bytes.slice(0)) }); // copy: pdf.js detaches what it gets
  const pdf = await task.promise;
  return {
    count: pdf.numPages, unit: 'หน้า', canOcr: true,
    close: () => task.destroy(), // frees the pdf.js worker and the file's bytes
    async getPage(i, { forceOcr = false } = {}) {
      const page = await pdf.getPage(i + 1);
      try { return await readPage(page, forceOcr); } finally { page.cleanup(); } // drawing data of every page read would pile up
    },
  };
  async function readPage(page, forceOcr) {
    if (!forceOcr) {
      const lines = await textLines(page, lib);
      const text = lines.map(l => l.text).join('\n');
      // a scan that also carries a little real text (a receive stamp, a page number) is still a scan
      const scan = text.replace(/\s/g, '').length < SCAN_MAX_CHARS && (await imageCover(page, lib)) >= 0.5;
      if (!needsOcr(text) && !scan) return blocksToHtml(lines) || EMPTY;
      if (!apiKey()) {
        if (scan || !text.trim()) throw new Error('หน้านี้เป็นภาพสแกน ไม่มีข้อความให้อ่าน ' + NEED_KEY);
        const strip = t => t.replace(/[\u0000\uFFFD]/g, '');
        const clean = lines.map(l => ({ ...l, text: strip(l.text), rows: l.rows?.map(r => r.map(c => ({ ...c, text: strip(c.text) }))) }));
        return blocksToHtml([{ type: 'paragraph', text: ROUGH_NOTE }, ...clean]);
      }
    }
    return ocrPage(await pageJpeg(page), apiKey());
  }
}

const SCAN_MAX_CHARS = 200; // a page with this much clean text has a real text layer, even over a background picture

// Largest share of the page covered by one picture. Only the scale of the drawing matrix matters for area,
// and the determinant of a product is the product of determinants, so a stack of scalars is enough.
async function imageCover(page, lib) {
  const { fnArray, argsArray } = await page.getOperatorList();
  const O = lib.OPS, IMAGE = [O.paintImageXObject, O.paintInlineImageXObject, O.paintImageXObjectRepeat, O.paintImageMaskXObject];
  const det = m => m ? m[0] * m[3] - m[1] * m[2] : 1;
  const [x0, y0, x1, y1] = page.view;
  let scale = 1, best = 0;
  const stack = [];
  fnArray.forEach((fn, k) => {
    const a = argsArray[k];
    if (fn === O.save) stack.push(scale);
    else if (fn === O.restore) scale = stack.pop() ?? 1;
    else if (fn === O.transform) scale *= det(a);
    else if (fn === O.paintFormXObjectBegin) { stack.push(scale); scale *= det(a[0]); }
    else if (fn === O.paintFormXObjectEnd) scale = stack.pop() ?? 1;
    else if (IMAGE.includes(fn)) best = Math.max(best, Math.abs(scale) / ((x1 - x0) * (y1 - y0)));
  });
  return best;
}

// Text items → printed lines: group by baseline, order left to right, one block per line
// Chrome/Edge PDFs draw some Thai marks as glyphs with no letter behind them, and keep each syllable's real text in
// ActualText. vendor/pdf.worker.min.mjs is patched to pass it on (search it for actualText): the syllable's glyphs
// are replaced by that text. Test: convert.html "marks.pdf (Chrome/Edge print)" fails if the patch is lost.
function useActualText(items) {
  const out = [], open = [];
  const into = () => open.at(-1)?.items ?? out;
  for (const it of items) {
    if (it.type === 'beginMarkedContent' || it.type === 'beginMarkedContentProps') open.push({ text: it.actualText, items: [] });
    else if (it.type === 'endMarkedContent') {
      const span = open.pop(), drawn = span?.items.filter(g => g.str?.trim()) ?? [];
      if (typeof span?.text === 'string' && drawn.length) {
        const [a, z] = [drawn[0], drawn.at(-1)];
        // a space pdf.js adds for a gap can land inside the span: keep it, it is not part of the syllable
        into().push(...span.items.filter(g => !g.str?.trim()), { ...a, str: span.text, width: z.transform[4] + z.width - a.transform[4] });
      } else into().push(...(span?.items ?? []));
    } else into().push(it);
  }
  for (const span of open) out.push(...span.items); // a span the page never closed
  return out;
}

// Text lines of a page, top to bottom, with bordered tables as real tables at their place among them.
async function textLines(page, lib) {
  const [{ items }, ops] = await Promise.all([page.getTextContent({ includeMarkedContent: true }), page.getOperatorList()]);
  const glyphs = useActualText(items).filter(it => it.str).map(it => ({
    s: it.str, x: it.transform[4], y: it.transform[5], w: it.width,
    h: Math.hypot(it.transform[2], it.transform[3]) || it.height || 1,
  }));
  const tables = findTables(rulings(ops, lib.OPS));
  const free = glyphs.filter(g => !tables.some(t => t.take(g)));
  const blocks = [];
  for (const t of tables) {
    const rows = t.rows();
    const cells = rows.flat().filter(c => c.text);
    if (cells.length >= 2) blocks.push({ y: t.top, type: 'table', rows, text: cells.map(c => c.text).join(' ') });
    else free.push(...t.glyphs); // a box or a drawing, not a table
  }
  const lines = toLines(free).filter(l => l.text);
  const median = lines.map(l => l.h).sort((a, b) => a - b)[lines.length >> 1] || 0;
  for (const l of lines) blocks.push({ y: l.y, type: l.h >= 1.3 * median && l.text.length < 120 ? 'heading' : 'paragraph', text: l.text });
  return blocks.sort((a, b) => b.y - a.y);
}

// Glyphs on the same baseline are one line; a gap wider than a quarter of the line height is a space.
function toLines(glyphs) {
  const lines = [];
  for (const g of [...glyphs].sort((a, b) => b.y - a.y)) {
    const line = lines.at(-1);
    if (line && Math.abs(line.y - g.y) < 0.5 * Math.max(line.h, g.h)) { line.items.push(g); line.h = Math.max(line.h, g.h); }
    else lines.push({ y: g.y, h: g.h, items: [g] });
  }
  return lines.map(line => {
    let s = '', end = -Infinity;
    for (const g of line.items.sort((a, b) => a.x - b.x)) {
      if (s && g.x - end > 0.25 * line.h && !/\s$/.test(s) && !/^\s/.test(g.s)) s += ' ';
      s += g.s;
      end = Math.max(end, g.x + g.w);
    }
    return { y: line.y, h: line.h, text: fixThai(s).replace(/\s+/g, ' ').trim() };
  });
}

// ---------- bordered tables ----------
// Borders are thin filled rectangles (Edge, Word) or stroked straight lines, in page space like the text.
// Lines closer than TOL are one border: Edge draws each cell's own box, 1.5pt from its neighbour's.
const TOL = 3;
// pdf.js path codes inside constructPath (DrawOPS in pdf.js: moveTo, lineTo, curveTo, quadraticCurveTo, closePath)
const [MOVE, LINE, CURVE, QUAD, CLOSE] = [0, 1, 2, 3, 4];

function rulings(ops, O) {
  const FILL = [O.fill, O.eoFill, O.fillStroke, O.eoFillStroke, O.closeFillStroke, O.closeEOFillStroke];
  const STROKE = [O.stroke, O.closeStroke, O.fillStroke, O.eoFillStroke, O.closeFillStroke, O.closeEOFillStroke];
  const mul = (m, n) => [m[0] * n[0] + m[2] * n[1], m[1] * n[0] + m[3] * n[1], m[0] * n[2] + m[2] * n[3],
    m[1] * n[2] + m[3] * n[3], m[0] * n[4] + m[2] * n[5] + m[4], m[1] * n[4] + m[3] * n[5] + m[5]];
  const segs = [], stack = [];
  const add = (x1, y1, x2, y2) => {
    if (Math.abs(y1 - y2) <= 1 && Math.abs(x1 - x2) > TOL) segs.push({ h: true, y: (y1 + y2) / 2, a: Math.min(x1, x2), b: Math.max(x1, x2) });
    else if (Math.abs(x1 - x2) <= 1 && Math.abs(y1 - y2) > TOL) segs.push({ h: false, x: (x1 + x2) / 2, a: Math.min(y1, y2), b: Math.max(y1, y2) });
  };
  let ctm = [1, 0, 0, 1, 0, 0];
  ops.fnArray.forEach((fn, k) => {
    const a = ops.argsArray[k];
    if (fn === O.save) stack.push(ctm);
    else if (fn === O.restore) ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
    else if (fn === O.transform) ctm = mul(ctm, a);
    else if (fn === O.paintFormXObjectBegin) { stack.push(ctm); if (a[0]) ctm = mul(ctm, a[0]); }
    else if (fn === O.paintFormXObjectEnd) ctm = stack.pop() ?? [1, 0, 0, 1, 0, 0];
    else if (fn === O.constructPath && (FILL.includes(a[0]) || STROKE.includes(a[0]))) {
      const d = ArrayBuffer.isView(a[1]) ? a[1] : a[1]?.[0];
      if (!d) return;
      const pt = (x, y) => [ctm[0] * x + ctm[2] * y + ctm[4], ctm[1] * x + ctm[3] * y + ctm[5]];
      const paths = [];
      for (let i = 0; i < d.length;) {
        const op = d[i++];
        if (op === MOVE) { paths.push({ pts: [pt(d[i], d[i + 1])], curved: false }); i += 2; }
        else if (op === LINE) { paths.at(-1)?.pts.push(pt(d[i], d[i + 1])); i += 2; }
        else if (op === CURVE || op === QUAD) { if (paths.at(-1)) paths.at(-1).curved = true; i += op === CURVE ? 6 : 4; }
        else if (op === CLOSE) { const p = paths.at(-1); if (p) p.pts.push(p.pts[0]); }
        else return; // a path format this code does not know: draw no borders from it
      }
      for (const { pts, curved } of paths) {
        if (curved || pts.length < 2) continue; // circles, stamps, rounded shapes
        if (STROKE.includes(a[0])) for (let j = 1; j < pts.length; j++) add(...pts[j - 1], ...pts[j]);
        if (FILL.includes(a[0])) { // a thin filled rectangle is a border drawn as a bar
          const xs = pts.map(p => p[0]), ys = pts.map(p => p[1]);
          const [x1, x2, y1, y2] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)];
          if (y2 - y1 <= TOL && x2 - x1 > y2 - y1) add(x1, (y1 + y2) / 2, x2, (y1 + y2) / 2);
          else if (x2 - x1 <= TOL && y2 - y1 > x2 - x1) add((x1 + x2) / 2, y1, (x1 + x2) / 2, y2);
        }
      }
    }
  });
  return segs;
}

// Borders that touch form one table; it needs at least 2 rows and 2 columns. A cell missing its right border
// merges with the next one (colspan), a cell missing its bottom border with the one below (rowspan).
// shortcut: tables with no vertical borders (lines only between rows) stay text lines; AI with a key reads them.
function findTables(segs) {
  const up = segs.map((_, i) => i);
  const root = i => up[i] === i ? i : (up[i] = root(up[i]));
  const meets = (h, v) => v.x >= h.a - TOL && v.x <= h.b + TOL && h.y >= v.a - TOL && h.y <= v.b + TOL;
  segs.forEach((h, i) => h.h && segs.forEach((v, j) => !v.h && meets(h, v) && (up[root(i)] = root(j))));
  const groups = new Map();
  segs.forEach((s, i) => groups.set(root(i), [...(groups.get(root(i)) ?? []), s]));
  const merge = vals => vals.sort((p, q) => p - q).reduce((out, v) => {
    const last = out.at(-1);
    if (last && v - last.at(-1) <= TOL) last.push(v); else out.push([v]);
    return out;
  }, []).map(c => c.reduce((p, q) => p + q, 0) / c.length);
  const tables = [];
  for (const g of groups.values()) {
    const H = g.filter(s => s.h), V = g.filter(s => !s.h);
    const xs = merge(V.map(v => v.x)), ys = merge(H.map(h => h.y)).reverse(); // ys from the top down
    if (xs.length < 3 || ys.length < 3) continue;
    const vAt = (x, y) => V.some(v => Math.abs(v.x - x) <= TOL && y >= v.a - TOL && y <= v.b + TOL);
    const hAt = (y, x) => H.some(h => Math.abs(h.y - y) <= TOL && x >= h.a - TOL && x <= h.b + TOL);
    const R = ys.length - 1, C = xs.length - 1, owner = [];
    let n = 0;
    for (let r = 0; r < R; r++) {
      owner.push([]);
      for (let c = 0; c < C; c++) {
        const my = (ys[r] + ys[r + 1]) / 2, mx = (xs[c] + xs[c + 1]) / 2;
        owner[r][c] = c && !vAt(xs[c], my) ? owner[r][c - 1] : r && !hAt(ys[r], mx) ? owner[r - 1][c] : n++;
      }
    }
    const glyphs = [], inCell = Array.from({ length: n }, () => []);
    tables.push({
      top: ys[0], glyphs,
      take(gl) { // the glyph belongs to this table if its middle is inside a cell
        const cx = gl.x + gl.w / 2, cy = gl.y + gl.h * 0.3;
        const c = xs.findIndex((x, i) => i < C && cx >= x && cx < xs[i + 1]);
        const r = ys.findIndex((y, i) => i < R && cy <= y && cy > ys[i + 1]);
        if (c < 0 || r < 0) return false;
        glyphs.push(gl);
        inCell[owner[r][c]].push(gl);
        return true;
      },
      rows() {
        const seen = new Set();
        return owner.map((row, r) => row.flatMap((id, c) => {
          if (seen.has(id)) return [];
          seen.add(id);
          let colspan = 1, rowspan = 1;
          while (c + colspan < C && owner[r][c + colspan] === id) colspan++;
          while (r + rowspan < R && owner[r + rowspan][c] === id) rowspan++;
          // a cell's lines wrap where Thai has no space: join Thai to Thai directly, anything else with a space
          const text = toLines(inCell[id]).map(l => l.text).filter(Boolean)
            .reduce((s, l) => !s ? l : s + (/[\u0E00-\u0E7F]$/.test(s) && /^[\u0E00-\u0E7F]/.test(l) ? '' : ' ') + l, '');
          return [{ text, colspan, rowspan }];
        }));
      },
    });
  }
  return tables;
}

// ---------- pictures for AI ----------

const MAX_SIDE = 2000; // pixels of the longer side: small print stays readable, the upload stays small
const toJpeg = canvas => canvas.toDataURL('image/jpeg', 0.85).split(',')[1];

// A photo is a document of one page that only AI can read. An <img> also turns it upright: phones store photos
// lying on their side with a note saying which way is up.
async function photoDocument(bytes, apiKey) {
  const img = new Image();
  img.src = URL.createObjectURL(new Blob([bytes]));
  try { await img.decode(); } finally { URL.revokeObjectURL(img.src); }
  const scale = Math.min(1, MAX_SIDE / Math.max(img.naturalWidth, img.naturalHeight));
  const canvas = document.createElement('canvas');
  canvas.width = Math.round(img.naturalWidth * scale);
  canvas.height = Math.round(img.naturalHeight * scale);
  const c = canvas.getContext('2d');
  c.fillStyle = '#ffffff'; // a see-through picture would turn black in a JPEG
  c.fillRect(0, 0, canvas.width, canvas.height);
  c.drawImage(img, 0, 0, canvas.width, canvas.height);
  const jpeg = toJpeg(canvas);
  return { count: 1, unit: 'หน้า', canOcr: true, getPage: () => ocrPage(jpeg, apiKey()) };
}

async function pageJpeg(page) {
  const base = page.getViewport({ scale: 1 });
  const viewport = page.getViewport({ scale: Math.min(3, MAX_SIDE / Math.max(base.width, base.height)) });
  const canvas = document.createElement('canvas');
  canvas.width = Math.ceil(viewport.width);
  canvas.height = Math.ceil(viewport.height);
  // 'print': no requestAnimationFrame, which the browser pauses while the window is hidden or minimized;
  // it also draws filled-in form fields and stamps meant to be printed
  await page.render({ canvas, viewport, background: '#ffffff', intent: 'print' }).promise;
  return toJpeg(canvas);
}

const GEMINI_URL = model => `https://generativelanguage.googleapis.com/v1beta/models/${model}:generateContent`;
// A free key gets about 20 requests a day on Flash but about 500 on Flash-Lite: once Flash's daily quota is
// used up, the rest of this session uses Flash-Lite. A paid key never hits a daily quota and stays on Flash.
const LITE = 'gemini-flash-lite-latest';
let model = 'gemini-flash-latest';
export let lastModel = ''; // the exact version behind the name above that read the last page (shown by accuracy.html)
const MAX_QUOTA_WAITS = 10; // a per-minute quota frees up within a minute: waiting beats failing
const OCR_PROMPT = `ถอดข้อความทั้งหมดในภาพหน้าเอกสารนี้ให้ตรงตามต้นฉบับทุกตัวอักษร
- อ่านจากบนลงล่าง ซ้ายไปขวา ห้ามข้าม ห้ามย่อ ห้ามสรุป ห้ามแปล ห้ามแก้คำผิด ห้ามเติมคำ
- 1 บรรทัดในภาพ = 1 รายการ type "paragraph" ส่วนบรรทัดที่เป็นหัวข้อใช้ type "heading"
- ตาราง = 1 รายการ type "table" ใส่ rows ทีละแถว แถวแรกคือหัวตาราง เซลล์ว่างใส่ ""
- รวมเลขหน้า หัวกระดาษ ท้ายกระดาษ และตัวอักษรในตราประทับ ตามตำแหน่งจริง
- อ่านลายมือเขียนด้วย ถอดตามที่เขียนจริง คำที่อ่านไม่ออกใส่ [อ่านไม่ออก] ตรงตำแหน่งนั้น ห้ามเดา
- ถ้าภาพเบลอ มืด หรือข้อความหลุดขอบภาพจนอ่านได้ไม่ครบ ให้รายการแรกเป็น paragraph "[คำเตือน: บอกสั้น ๆ ว่าอะไรอ่านไม่ได้ และควรถ่ายใหม่อย่างไร]"
- รูปที่ไม่มีตัวอักษร ใส่ paragraph "[รูปภาพ: คำอธิบายสั้น ๆ]" เช่น "[รูปภาพ: ลายเซ็น]"
- หน้าว่างตอบ []
Transcribe every character exactly as printed or handwritten. Never summarize, translate, correct, reorder or skip anything.`;
const OCR_SCHEMA = { type: 'ARRAY', items: { type: 'OBJECT', required: ['type'], properties: {
  type: { type: 'STRING', enum: ['heading', 'paragraph', 'table'] },
  text: { type: 'STRING' },
  rows: { type: 'ARRAY', items: { type: 'ARRAY', items: { type: 'STRING' } } },
} } };
const sleep = ms => new Promise(r => setTimeout(r, ms));
const OCR_TIMEOUT = 120_000; // one page normally takes seconds; a hung request must not stall the whole conversion

async function ocrPage(jpeg, key) {
  if (!key) throw new Error(NEED_KEY);
  const body = JSON.stringify({
    contents: [{ parts: [{ inline_data: { mime_type: 'image/jpeg', data: jpeg } }, { text: OCR_PROMPT }] }],
    generationConfig: { temperature: 0, responseMimeType: 'application/json', responseSchema: OCR_SCHEMA },
  });
  for (let attempt = 0, waits = 0; ;) {
    let res;
    try {
      res = await fetch(GEMINI_URL(model), { method: 'POST', headers: { 'content-type': 'application/json', 'x-goog-api-key': key }, body, signal: AbortSignal.timeout(OCR_TIMEOUT) });
    } catch (e) {
      if (e.name === 'TimeoutError') throw new Error('AI ไม่ตอบภายใน 2 นาที กรุณากด "ลองแปลงใหม่" อีกครั้ง');
      throw new Error('เชื่อมต่ออินเทอร์เน็ตไม่ได้ จึงให้ AI อ่านหน้านี้ไม่ได้ กรุณาตรวจสอบอินเทอร์เน็ตแล้วลองใหม่');
    }
    if (res.ok) {
      const data = await res.json();
      lastModel = data.modelVersion || model;
      const text = data.candidates?.[0]?.content?.parts?.map(p => p.text || '').join('');
      if (!text) throw new Error(`AI ไม่ส่งข้อความกลับมา (${data.candidates?.[0]?.finishReason || data.promptFeedback?.blockReason || 'ไม่ทราบสาเหตุ'}) ลองใหม่อีกครั้ง`);
      let blocks;
      try { blocks = JSON.parse(text); } catch { throw new Error('AI ตอบกลับผิดรูปแบบ ลองใหม่อีกครั้ง'); }
      return blocksToHtml(Array.isArray(blocks) ? blocks : []) || EMPTY;
    }
    const error = (await res.json().catch(() => ({}))).error || {};
    if (res.status === 429) {
      const details = error.details || [];
      if (details.some(d => d.violations?.some(v => /PerDay/i.test(v.quotaId || '')))) {
        if (model !== LITE) { model = LITE; continue; }
        throw new Error('โควตา AI แบบฟรีของวันนี้หมดแล้ว กรุณากด "ลองแปลงใหม่" พรุ่งนี้ หรือผูกบัญชีชำระเงินให้คีย์ Gemini เพื่อไม่ติดโควตา');
      }
      if (waits++ < MAX_QUOTA_WAITS) { // Google says how long until the per-minute quota frees up
        const s = parseFloat(details.find(d => d.retryDelay)?.retryDelay);
        await sleep(s >= 0 ? s * 1000 + 250 : 1000 * 3 ** Math.min(waits - 1, 3));
        continue;
      }
      throw new Error('ใช้ AI ถี่เกินโควตา รอสักครู่แล้วกด "ลองแปลงใหม่"');
    }
    if (res.status >= 500 && attempt++ < 3) { await sleep(1000 * 3 ** (attempt - 1)); continue; }
    const detail = error.message || '';
    if (res.status === 401 || res.status === 403 || /api key/i.test(detail)) throw new Error(`คีย์ Gemini ไม่ถูกต้องหรือไม่มีสิทธิ์ใช้งาน (HTTP ${res.status})`);
    throw new Error(`AI อ่านหน้านี้ไม่สำเร็จ (HTTP ${res.status}) ลองใหม่อีกครั้ง`);
  }
}
