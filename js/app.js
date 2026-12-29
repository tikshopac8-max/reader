// The two screens (document hub, reader), page-by-page conversion in the background, shortcuts and resume.
import { openDocument, kindOf, isRough } from './convert.js';
import { getDoc, putDoc, allDocs, putPage, putPages } from './store.js';
import * as drive from './drive.js';

const $ = id => document.getElementById(id);
const hub = $('hub'), reader = $('reader'), pageH = $('page-h'), pageEl = $('page'), live = $('live');
const apiKey = () => localStorage.getItem('geminiKey') || '';

let cur = null;  // document record on screen; the very object the converter writes into
let conv = null; // { doc, opened, errors, running } for the one document being converted

function announce(msg) {
  live.textContent = '';
  setTimeout(() => { live.textContent = msg; }, 60); // emptying first makes NVDA repeat an identical message
}
// `moved`: the reading position changed. Only then is it newer: merely looking at a page on a device with an old
// position must not make that old position win over another device's.
function save(d, moved = false) {
  if (moved || !d.updated) d.updated = Date.now();
  if (moved && d.source === 'drive') syncLater();
  return putDoc(d).catch(e => announce('บันทึกตำแหน่งไม่สำเร็จ: ' + e.message));
}
function button(label, onClick) {
  const b = document.createElement('button');
  b.type = 'button';
  b.textContent = label;
  b.addEventListener('click', onClick);
  return b;
}

// ---------- router: no hash = hub, "#doc=<id>" = reader (the browser's Back button works) ----------
// pushState, not location.hash: changing the hash scrolls the page before we can save the reading position
history.scrollRestoration = 'manual';
const docHash = id => '#doc=' + encodeURIComponent(id);
function go(hash) {
  if (location.hash !== hash) history.pushState(null, '', hash || location.pathname + location.search);
  route();
}
addEventListener('popstate', route);

async function route() {
  flushPosition();
  const id = new URLSearchParams(location.hash.slice(1)).get('doc');
  if (id?.startsWith('drive:')) await sync().catch(e => console.warn('position sync failed', e)); // pick up another device's position
  const doc = id && (conv?.doc.id === id ? conv.doc : await getDoc(id));
  if (doc) showReader(doc); else showHub();
}

// ---------- hub ----------

async function showHub() {
  cur = null;
  reader.hidden = true;
  hub.hidden = false;
  document.title = 'คลังเอกสาร — อ่านเอกสาร';
  $('drive-on').hidden = !drive.isConfigured();
  $('drive-off').hidden = drive.isConfigured();
  $('shoot-row').hidden = !matchMedia('(pointer: coarse)').matches; // a computer has no camera to open: it only picks files
  await renderRecent();
  hub.querySelector('h1').focus();
}

async function renderRecent() {
  const docs = (await allDocs()).sort((a, b) => b.updated - a.updated);
  $('recent').replaceChildren(...docs.map(d => {
    const li = document.createElement('li');
    li.append(button(recentLabel(d), () => openRecent(d)));
    return li;
  }));
  $('recent-empty').hidden = docs.length > 0;
}

async function openRecent(d) {
  // inside the click: the sign-in popup is allowed now, and route() then fetches another device's position
  if (d.source === 'drive' && drive.isConfigured() && !drive.isSignedIn()) {
    try { await drive.signIn(); } catch (e) { announce(`Google Drive: ${e.message} จะเปิดจากตำแหน่งที่จำไว้ในเครื่องนี้`); }
  }
  go(docHash(d.id));
}

function recentLabel(d) {
  const n = d.done ?? 0; // the library list has no pages, only how many are converted
  return `${d.name} — อ่านถึง${d.unit} ${d.page + 1} จาก ${d.count}` + (n < d.count ? ` (แปลงแล้ว ${n} จาก ${d.count})` : '');
}

$('shoot').addEventListener('click', () => $('camera').click());
$('file').addEventListener('change', e => openLocal(e.target));
// phones call every photo "image.jpg": the time tells them apart in the list
$('camera').addEventListener('change', e => openLocal(e.target, 'รูปถ่าย ' + new Date().toLocaleString('th-TH', { dateStyle: 'medium', timeStyle: 'short' })));

async function openLocal(input, name) {
  const f = input.files[0];
  input.value = '';
  if (!f) return;
  name ||= f.name;
  const kind = kindOf(f.name, f.type);
  if (!kind) return announce('เปิดไม่ได้: รองรับเฉพาะไฟล์ PDF, Word (.docx), PowerPoint (.pptx) และรูปภาพ');
  announce(`กำลังเปิด ${name}`);
  try {
    const bytes = await f.arrayBuffer();
    // identified by content: two different memos with the same name are two documents, a copy is the same one
    const hash = [...new Uint8Array(await crypto.subtle.digest('SHA-256', bytes))].map(b => b.toString(16).padStart(2, '0')).join('');
    await openFile({ id: 'local:' + hash, name, source: 'local', version: hash, kind, bytes });
  } catch (err) {
    announce(`เปิดไฟล์ ${name} ไม่ได้: ${err.message}`);
  }
}

function showKeyState() {
  $('key-state').textContent = apiKey() ? 'บันทึกคีย์ไว้แล้ว พิมพ์ใหม่เพื่อเปลี่ยน' : 'ยังไม่มีคีย์';
}
$('key-form').addEventListener('submit', e => {
  e.preventDefault();
  const v = $('key').value.trim();
  if (!v) return announce('กรุณาพิมพ์คีย์ก่อนกดบันทึก');
  localStorage.setItem('geminiKey', v);
  $('key').value = '';
  showKeyState();
  announce('บันทึกคีย์ Gemini แล้ว');
  if (conv) { conv.errors = {}; pump(); } // pages that failed for lack of a key are tried again
});

// ---------- opening and converting ----------

async function openFile({ id, name, source, driveId, mimeType, version, kind, bytes }) {
  const opened = await openDocument(bytes, kind, { apiKey });
  const old = conv?.doc.id === id ? conv.doc : await getDoc(id);
  const same = old && old.version === version && old.kind === kind && old.count === opened.count;
  // a changed file is converted again from scratch, keeping the page the reader had reached
  const doc = same ? old : { id, kind, pages: [], page: Math.max(0, Math.min(old?.page ?? 0, opened.count - 1)), block: 0 };
  Object.assign(doc, { name, source, driveId, mimeType, version, unit: opened.unit, count: opened.count });
  if (!same) await putPages(doc); // drops the pages of the earlier version
  await save(doc);
  conv?.opened.close?.(); // only one document is converted at a time; the old PDF would stay in memory
  conv = { doc, opened, errors: {}, tried: new Set(), running: false };
  navigator.storage?.persist?.();
  pump();
  go(docHash(id));
}

// Converts missing pages one at a time: the reading page first, then the ones after it, then the rest.
async function pump() {
  const c = conv;
  if (!c || c.running) return;
  c.running = true;
  try {
    for (;;) {
      const d = c.doc;
      const from = d.page;
      // rough: shown without a key. With a key AI redoes it; without one it is read again once per opening, since a
      // newer version of this app may read it right (a page saved before ActualText was read)
      const todo = k => !d.pages[k] || (isRough(d.pages[k]) && (apiKey() || !c.tried.has(k)));
      const i = [...Array(d.count).keys()].map(k => (k + from) % d.count).find(k => todo(k) && !(k in c.errors));
      if (i === undefined) return;
      c.tried.add(i);
      const old = d.pages[i];
      try { d.pages[i] = await c.opened.getPage(i); } catch (e) { c.errors[i] = e.message; }
      if (d.pages[i] === old && !(i in c.errors)) { if (conv !== c) return; continue; } // read again, same text: nothing to say
      if (d.pages[i]) await putPage(d.id, i, d.pages[i]).catch(e => announce('บันทึกหน้าที่แปลงแล้วไม่สำเร็จ: ' + e.message));
      if (conv !== c) return;
      await save(d); // the record's count of converted pages
      if (cur === d && d.page === i) pageReady(i);
    }
  } finally { c.running = false; }
}

function pageReady(i) {
  const a = document.activeElement;
  const waiting = !a || a === document.body || a === pageH || pageEl.contains(a);
  render({ resume: waiting, focus: waiting }); // the paragraph saved for this page is still pending
  announce(cur.pages[i] ? `${cur.unit} ${i + 1} พร้อมอ่านแล้ว` : `แปลง${cur.unit} ${i + 1} ไม่สำเร็จ: ${conv.errors[i]}`);
}

// ---------- reader ----------

function showReader(doc) {
  cur = doc;
  hub.hidden = true;
  reader.hidden = false;
  const u = doc.unit;
  $('doc-title').textContent = doc.name;
  reader.querySelector('nav [data-act=prev]').textContent = `${u}ก่อนหน้า`;
  reader.querySelector('nav [data-act=next]').textContent = `${u}ถัดไป`;
  reader.querySelector('nav [data-act=goto]').textContent = `ไป${u}ที่…`;
  $('goto-label').textContent = `ไป${u}ที่ (พิมพ์เลข 1 ถึง ${doc.count} แล้วกด Enter)`;
  $('goto-form').hidden = true;
  render({ resume: true });
}

const blocks = () => [...pageEl.children];

function render({ resume = false, focus = true } = {}) {
  const d = cur, i = d.page, u = d.unit;
  pageH.textContent = `${u} ${i + 1} จาก ${d.count}`;
  document.title = `${u} ${i + 1} — ${d.name}`;
  if (d.pages[i]) pageEl.innerHTML = d.pages[i]; // sanitized when it was converted
  else pageEl.replaceChildren(...missing(d, i));
  // a photo is not kept after it was read, so it can only be read again until the app is closed
  $('ocr').hidden = !(d.pages[i] && (d.kind === 'pdf' || (d.kind === 'image' && conv?.doc === d)));
  const last = i >= d.count - 1;
  $('end-next').dataset.act = last ? 'hub' : 'next';
  $('end-next').textContent = last ? 'จบเอกสารแล้ว กลับคลังเอกสาร' : `ไป${u}ถัดไป (${u} ${i + 2})`;
  if (!focus) return;
  const b = resume && d.pages[i] && d.block > 0 && blocks()[d.block];
  if (b) {
    b.tabIndex = -1;
    b.focus(); // moves NVDA's reading cursor here
    b.scrollIntoView({ block: 'start' });
  } else {
    scrollTo(0, 0);
    pageH.focus();
  }
  if (resume && (i > 0 || d.block > 0)) announce(`อ่านต่อจาก${u} ${i + 1}`);
}

function missing(d, i) {
  const p = document.createElement('p');
  const err = conv?.doc === d ? conv.errors[i] : undefined;
  if (err) {
    p.textContent = `แปลง${d.unit}นี้ไม่สำเร็จ: ${err}`;
    return [p, button('ลองแปลงใหม่', () => { delete conv.errors[i]; render(); pump(); })];
  }
  if (conv?.doc === d) {
    p.textContent = `กำลังแปลง${d.unit} ${i + 1} กรุณารอสักครู่ ระบบจะแจ้งเมื่อพร้อมอ่าน`;
    return [p];
  }
  if (d.source === 'drive') {
    p.textContent = `ยังไม่ได้แปลง${d.unit}นี้ในเครื่องนี้ ต้องเชื่อมต่อ Google Drive เพื่อดาวน์โหลดไฟล์มาแปลงต่อ`;
    return drive.isConfigured() ? [p, button('เชื่อมต่อ Google Drive แล้วแปลงต่อ', () => resumeDrive(d))] : [p];
  }
  if (d.kind === 'image') { // shortcut: an unread photo is lost when the app closes, store it if that happens to people
    p.textContent = 'ยังไม่ได้อ่านรูปนี้ และแอปไม่ได้เก็บรูปไว้ กรุณากลับคลังเอกสาร แล้วถ่ายหรือเลือกรูปใหม่';
    return [p, button('กลับคลังเอกสาร', () => go(''))];
  }
  p.textContent = `ยังไม่ได้แปลง${d.unit}นี้ กรุณาเลือกไฟล์ "${d.name}" จากเครื่องอีกครั้งเพื่อแปลงต่อ`;
  return [p, button('เลือกไฟล์อีกครั้ง', () => $('file').click())];
}

function gotoPage(n) {
  const d = cur;
  if (n < 0) return announce(`นี่คือ${d.unit}แรกแล้ว`);
  if (n >= d.count) return announce(`นี่คือ${d.unit}สุดท้ายแล้ว`);
  d.page = n;
  d.block = 0;
  save(d, true);
  $('goto-form').hidden = true;
  render();
  pump(); // if this page is not converted yet, it goes next
}

async function reOcr() {
  const c = conv, d = cur, i = d.page;
  if (c?.doc !== d) { // the original file is not in memory after a restart: get it again first
    announce(`ต้องเปิดไฟล์ ${d.name} อีกครั้งก่อน แล้วกดปุ่มนี้ใหม่ จึงจะให้ AI อ่านหน้านี้ใหม่ได้`);
    if (d.source === 'drive') { if (drive.isConfigured()) resumeDrive(d); } else $('file').click();
    return;
  }
  announce(`กำลังให้ AI อ่าน${d.unit}นี้ใหม่ กรุณารอสักครู่`);
  $('ocr').disabled = true;
  try {
    d.pages[i] = await c.opened.getPage(i, { forceOcr: true });
    await putPage(d.id, i, d.pages[i]);
    if (cur === d && d.page === i) { render({ focus: false }); pageH.focus(); announce(`AI อ่าน${d.unit}นี้ใหม่เสร็จแล้ว`); }
  } catch (e) {
    announce('AI อ่านไม่สำเร็จ: ' + e.message);
  } finally { $('ocr').disabled = false; }
}

const actions = {
  prev: () => gotoPage(cur.page - 1),
  next: () => gotoPage(cur.page + 1),
  goto: () => { $('goto-form').hidden = false; $('goto-n').value = ''; $('goto-n').focus(); },
  cancelGoto: () => { $('goto-form').hidden = true; pageH.focus(); },
  where: () => announce(`กำลังอยู่ที่${cur.unit} ${cur.page + 1} จาก ${cur.count}`),
  mark: async () => {
    trackPosition();
    await save(cur, true);
    const msg = `บันทึกคั่น${cur.unit} ${cur.page + 1} เรียบร้อย`;
    if (cur.source !== 'drive' || !drive.isSignedIn()) return announce(msg);
    if (!drive.canSync()) return announce(msg + ' ในเครื่องนี้ (ไม่ได้อนุญาตให้เก็บตำแหน่งใน Google Drive จึงอ่านต่อบนเครื่องอื่นไม่ได้)');
    try { await sync(); announce(msg + ' และส่งไปยัง Google Drive แล้ว'); } // B is the way to hand over to another device now
    catch (e) { announce(msg + ' ในเครื่องนี้ แต่ส่งไป Google Drive ไม่สำเร็จ: ' + e.message); }
  },
  hub: () => go(''),
  ocr: reOcr,
};
reader.addEventListener('click', e => {
  const act = e.target.closest('[data-act]')?.dataset.act;
  if (act) actions[act]();
});

// e.code, not e.key: with the Thai keyboard layout on, the N key gives "ื" but its code is still KeyN
const KEYS = { KeyN: 'next', KeyP: 'prev', KeyG: 'goto', KeyL: 'where', KeyB: 'mark' };
document.addEventListener('keydown', e => {
  const act = KEYS[e.code];
  if (!act || reader.hidden || !e.altKey || !e.shiftKey || e.ctrlKey || e.metaKey) return;
  e.preventDefault();
  actions[act]();
});

$('goto-form').addEventListener('submit', e => {
  e.preventDefault();
  const n = parseInt($('goto-n').value.replace(/[๐-๙]/g, c => c.charCodeAt(0) - 0x0E50), 10); // Thai digits too
  if (n >= 1 && n <= cur.count) gotoPage(n - 1); else announce(`กรุณาพิมพ์เลข 1 ถึง ${cur.count}`);
});
$('goto-n').addEventListener('keydown', e => {
  if (e.key === 'Escape') return actions.cancelGoto();
  // with the Thai layout the number row types Thai letters ("/" for 2): take the digit printed on the key
  const digit = /^(?:Digit|Numpad)(\d)$/.exec(e.code);
  if (digit && e.key !== digit[1] && !e.shiftKey && !e.ctrlKey && !e.altKey && !e.metaKey) {
    e.preventDefault();
    e.target.setRangeText(digit[1], e.target.selectionStart, e.target.selectionEnd, 'end');
  }
});

// Reading position = the first block still on screen; NVDA scrolls the page as its cursor moves
function trackPosition() {
  if (!cur || reader.hidden || !cur.pages[cur.page]) return; // a "not converted yet" message is not a position
  const i = blocks().findIndex(el => el.getBoundingClientRect().bottom > 0);
  if (i >= 0 && i !== cur.block) { cur.block = i; save(cur, true); }
}
let scrollTimer;
addEventListener('scroll', () => { clearTimeout(scrollTimer); scrollTimer = setTimeout(trackPosition, 500); }, { passive: true });
function flushPosition() { clearTimeout(scrollTimer); trackPosition(); } // closing or leaving must not lose the last scroll
addEventListener('pagehide', flushPosition);
document.addEventListener('visibilitychange', () => { if (document.hidden) flushPosition(); });
pageEl.addEventListener('focusin', e => {
  const i = blocks().findIndex(el => el.contains(e.target));
  if (cur?.pages[cur.page] && i >= 0 && i !== cur.block) { cur.block = i; save(cur, true); }
});

// ---------- Google Drive ----------

$('drive-pick').addEventListener('click', async () => {
  try {
    await drive.signIn();
    const synced = sync().catch(e => console.warn('position sync failed', e)); // runs while the picker is open
    const f = await drive.pick();
    await synced;
    if (f) await openDrive(f); else $('drive-pick').focus();
  } catch (e) {
    announce('Google Drive: ' + e.message);
  }
});

async function openDrive(f) {
  const kind = kindOf(f.name, f.mimeType);
  if (!kind) return announce('เปิดไม่ได้: รองรับเฉพาะ PDF, Word (.docx), PowerPoint (.pptx), Google เอกสาร และ Google สไลด์');
  announce(`กำลังดาวน์โหลด ${f.name}`);
  const { bytes, version } = await drive.fetchFile(f);
  await openFile({ id: 'drive:' + f.id, name: f.name, source: 'drive', driveId: f.id, mimeType: f.mimeType, version, kind, bytes });
}

async function resumeDrive(d) {
  try {
    await drive.signIn();
    // nothing on this page was read here yet, so another device's newer position may move it (null: move anything)
    await sync(null).catch(e => console.warn('position sync failed', e));
    await openDrive({ id: d.driveId, name: d.name, mimeType: d.mimeType });
  } catch (e) {
    announce('Google Drive: ' + e.message);
  }
}

// Reading positions of Drive files travel between devices in positions.json in the app's hidden Drive folder.
// Per document the newer position wins, except that the page someone is reading now is never moved.
let syncTimer;
function syncLater() {
  if (!drive.canSync()) return;
  clearTimeout(syncTimer);
  syncTimer = setTimeout(() => sync().catch(e => console.warn('position sync failed', e)), 5000);
}
async function sync(keep = cur) {
  if (!drive.canSync()) return;
  clearTimeout(syncTimer);
  const remote = await drive.loadPositions();
  const local = Object.fromEntries((await allDocs()).filter(d => d.source === 'drive').map(d => [d.id, d]));
  if (conv?.doc.source === 'drive') local[conv.doc.id] = conv.doc; // the live objects, not stale copies
  if (cur?.source === 'drive') local[cur.id] = cur;
  const m = drive.mergePositions(local, remote, keep);
  for (const [id, r] of m.pull) {
    const l = local[id]; // putDoc, not save: keep the other device's time
    await putDoc(l ? Object.assign(l, { page: Math.max(0, Math.min(r.page, l.count - 1)), block: r.block, updated: r.updated })
                   : { id, source: 'drive', pages: [], ...r });
  }
  if (m.push) await drive.savePositions(m.remote);
  if (!hub.hidden) renderRecent();
}

showKeyState();
route();
