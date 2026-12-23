// Every page's HTML goes through here: an allowlist sanitizer, and a builder for plain blocks (PDF lines, OCR, slides).

const KEEP = new Set(['P', 'UL', 'OL', 'LI', 'TABLE', 'THEAD', 'TBODY', 'TR', 'TH', 'TD', 'STRONG', 'EM', 'BR']);
// h1/h2 are the reader's own (document title, page heading), so document headings start at h3
const SHIFT = { H1: 'h3', H2: 'h4', H3: 'h5', H4: 'h6', H5: 'h6', H6: 'h6' };
const DROP = new Set(['SCRIPT', 'STYLE', 'TEMPLATE', 'IFRAME', 'OBJECT', 'EMBED', 'SVG', 'MATH', 'NOSCRIPT', 'HR',
  'HEAD', 'TITLE', 'LINK', 'META', 'BASE', 'FORM', 'INPUT', 'BUTTON', 'TEXTAREA', 'SELECT']);

export function sanitize(html) {
  const t = document.createElement('template'); // inert: nothing runs or loads while parsing
  t.innerHTML = html;
  clean(t.content);
  for (const table of t.content.querySelectorAll('table')) if (!table.querySelector('th')) firstRowAsHeader(table);
  return t.innerHTML;
}

function clean(parent) {
  for (const n of [...parent.childNodes]) {
    if (n.nodeType === Node.TEXT_NODE) continue;
    const name = n.nodeName.toUpperCase();
    if (n.nodeType !== Node.ELEMENT_NODE || DROP.has(name)) { n.remove(); continue; }
    if (name === 'IMG') {
      const alt = (n.getAttribute('alt') || '').trim();
      n.replaceWith(alt ? `[รูปภาพ: ${alt}]` : '[รูปภาพ]');
      continue;
    }
    clean(n);
    const tag = SHIFT[name] || (KEEP.has(name) && name.toLowerCase());
    if (!tag) { n.replaceWith(...n.childNodes); continue; } // unknown wrapper (a, span, div…): keep its text only
    if (/^(p|li|h\d)$/.test(tag) && !n.textContent.trim()) { n.remove(); continue; }
    const el = document.createElement(tag); // fresh element: no attribute of the source survives
    if (tag === 'td' || tag === 'th') copySpans(n, el);
    el.append(...n.childNodes);
    n.replaceWith(el);
  }
}

function copySpans(from, to) {
  for (const a of ['colspan', 'rowspan']) {
    const v = parseInt(from.getAttribute(a), 10);
    if (v > 1) to.setAttribute(a, String(Math.min(v, 100)));
  }
}

function firstRowAsHeader(table) {
  const tr = table.querySelector('tr');
  if (!tr) return;
  for (const td of [...tr.children]) {
    const th = document.createElement('th');
    copySpans(td, th);
    th.append(...td.childNodes);
    td.replaceWith(th);
  }
}

// blocks: {type: 'heading'|'paragraph'|'table', text?, rows?: (string | {text, colspan?, rowspan?})[][]}
export function blocksToHtml(blocks) {
  const box = document.createElement('div');
  const add = (parent, tag, text) => { const el = parent.appendChild(document.createElement(tag)); el.textContent = text; return el; };
  for (const b of blocks) {
    if (b.type === 'table') {
      if (!b.rows?.length) continue;
      const table = box.appendChild(document.createElement('table'));
      b.rows.forEach((row, i) => {
        const tr = table.appendChild(document.createElement('tr'));
        for (const cell of row) {
          const c = cell && typeof cell === 'object' ? cell : { text: String(cell ?? '') }; // AI replies may hold numbers
          const el = add(tr, i ? 'td' : 'th', String(c.text ?? ''));
          if (c.colspan > 1) el.colSpan = c.colspan;
          if (c.rowspan > 1) el.rowSpan = c.rowspan;
        }
      });
    } else if (b.text?.trim()) add(box, b.type === 'heading' ? 'h3' : 'p', b.text.trim());
  }
  return box.innerHTML;
}
