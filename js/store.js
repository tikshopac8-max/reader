// IndexedDB in this browser. Per document a small record (name, reading position, `done` = pages converted) and,
// apart from it, one record per converted page: saving a position never rewrites the pages, and the library list
// never loads them. Nothing leaves the device.
const PAGES = id => IDBKeyRange.bound([id, 0], [id, Infinity]);

const db = new Promise((resolve, reject) => {
  const req = indexedDB.open('nvda-reader', 2);
  req.onupgradeneeded = e => {
    const d = req.result;
    if (e.oldVersion < 1) d.createObjectStore('docs', { keyPath: 'id' });
    if (e.oldVersion < 2) {
      const pages = d.createObjectStore('pages', { keyPath: ['id', 'i'] });
      // version 1 kept every page inside the document record: move them out
      req.transaction.objectStore('docs').openCursor().onsuccess = ev => {
        const c = ev.target.result;
        if (!c) return;
        const { pages: list = [], ...meta } = c.value;
        list.forEach((html, i) => { if (html) pages.put({ id: meta.id, i, html }); });
        c.update({ ...meta, done: list.filter(Boolean).length });
        c.continue();
      };
    }
  };
  req.onsuccess = () => {
    req.result.onversionchange = () => req.result.close(); // a newer version of the app opened in another tab
    resolve(req.result);
  };
  req.onerror = () => reject(req.error);
});

// fn(tx) returns a request (its result is resolved) or a function called once the transaction is done
function run(names, mode, fn) {
  return db.then(d => new Promise((resolve, reject) => {
    const tx = d.transaction(names, mode);
    const out = fn(tx);
    tx.oncomplete = () => resolve(typeof out === 'function' ? out() : out?.result);
    tx.onerror = tx.onabort = () => reject(tx.error);
  }));
}

// The reading position is mirrored in localStorage, which is written at once: an IndexedDB write started
// while the tab closes is lost, and closing right after reading must not lose the last paragraph.
const POS = id => 'pos:' + id;
function withPos(d) {
  const m = d && JSON.parse(localStorage.getItem(POS(d.id)) || 'null');
  return m && m.updated > d.updated ? Object.assign(d, m) : d;
}

// the document with its pages (a sparse array: pages not converted yet are missing)
export const getDoc = id => run(['docs', 'pages'], 'readonly', tx => {
  const meta = tx.objectStore('docs').get(id);
  const pages = tx.objectStore('pages').getAll(PAGES(id));
  return () => meta.result && withPos({ ...meta.result, pages: pages.result.reduce((a, p) => { a[p.i] = p.html; return a; }, []) });
});

// every document, without pages
export const allDocs = () => run(['docs'], 'readonly', tx => tx.objectStore('docs').getAll()).then(docs => docs.map(withPos));

// the document record only; its pages are written with putPage / putPages
export function putDoc(doc) {
  localStorage.setItem(POS(doc.id), JSON.stringify({ page: doc.page, block: doc.block, updated: doc.updated }));
  const { pages, ...meta } = doc;
  if (pages) meta.done = pages.filter(Boolean).length;
  return run(['docs'], 'readwrite', tx => tx.objectStore('docs').put(meta));
}

export const putPage = (id, i, html) => run(['pages'], 'readwrite', tx => tx.objectStore('pages').put({ id, i, html }));

// all of a document's pages, replacing whatever was stored for it (a changed file starts again)
export const putPages = doc => run(['pages'], 'readwrite', tx => {
  const s = tx.objectStore('pages');
  s.delete(PAGES(doc.id));
  doc.pages.forEach((html, i) => { if (html) s.put({ id: doc.id, i, html }); });
});
