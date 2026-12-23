// Google Drive: pick files (drive.file), download them, and sync reading positions (drive.appdata).
import { GOOGLE_CLIENT_ID, GOOGLE_API_KEY, GOOGLE_APP_ID } from '../config.js';

export const isConfigured = () => Boolean(GOOGLE_CLIENT_ID && GOOGLE_API_KEY && GOOGLE_APP_ID);

const DRIVE_FILE = 'https://www.googleapis.com/auth/drive.file';   // only files the user picks
const APPDATA = 'https://www.googleapis.com/auth/drive.appdata';   // the app's hidden folder (reading positions)
const FILES = 'https://www.googleapis.com/drive/v3/files';
const UPLOAD = 'https://www.googleapis.com/upload/drive/v3/files';
const MIME = [
  'application/pdf',
  'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  'application/vnd.google-apps.document',
  'application/vnd.google-apps.presentation',
];
const EXPIRED = 'การเชื่อมต่อ Google Drive หมดอายุ กรุณากดปุ่ม "เลือกไฟล์จาก Google Drive" อีกครั้ง';

function loadScript(src) {
  return new Promise((resolve, reject) => {
    const s = document.createElement('script');
    s.src = src;
    s.onload = resolve;
    s.onerror = () => reject(new Error('โหลดส่วนเชื่อมต่อ Google ไม่ได้ กรุณาตรวจสอบอินเทอร์เน็ต'));
    document.head.append(s);
  });
}
// loaded at start: the sign-in popup must open within the click, before the browser stops counting it as one
const scripts = isConfigured()
  ? Promise.all([loadScript('https://accounts.google.com/gsi/client'), loadScript('https://apis.google.com/js/api.js')])
  : Promise.resolve();
scripts.catch(() => {}); // reported when the button is pressed

let token = null, expires = 0, appdata = false, client = null, answer = null; // the token lives in memory only (about one hour)
export const isSignedIn = () => Boolean(token) && Date.now() < expires - 60_000;
// the consent screen lets the user allow files but not the hidden folder: files still open, positions just do not travel
export const canSync = () => isSignedIn() && appdata;

export async function signIn() {
  if (isSignedIn()) return;
  await scripts;
  client ||= google.accounts.oauth2.initTokenClient({
    client_id: GOOGLE_CLIENT_ID,
    scope: `${DRIVE_FILE} ${APPDATA}`,
    callback: r => answer(r),
    error_callback: e => answer({ error: e.type }),
  });
  const r = await new Promise(resolve => { answer = resolve; client.requestAccessToken({ prompt: '' }); });
  if (r.error) {
    throw new Error({
      popup_closed: 'ปิดหน้าต่างลงชื่อเข้าใช้ Google ก่อนเสร็จ',
      popup_failed_to_open: 'เบราว์เซอร์บล็อกหน้าต่างลงชื่อเข้าใช้ Google กรุณาอนุญาตป๊อปอัปสำหรับเว็บนี้แล้วลองใหม่',
      access_denied: 'ไม่ได้อนุญาตให้เข้าถึง Google Drive',
    }[r.error] || 'ลงชื่อเข้าใช้ Google ไม่สำเร็จ กรุณาลองใหม่');
  }
  if (!google.accounts.oauth2.hasGrantedAllScopes(r, DRIVE_FILE)) {
    throw new Error('ต้องอนุญาตให้แอปเปิดไฟล์ที่คุณเลือกใน Google Drive จึงจะอ่านได้ กรุณาลองใหม่และติ๊กอนุญาต');
  }
  token = r.access_token;
  expires = Date.now() + r.expires_in * 1000;
  appdata = google.accounts.oauth2.hasGrantedAllScopes(r, APPDATA);
}

async function api(url, init = {}) {
  if (!isSignedIn()) throw new Error(EXPIRED);
  const res = await fetch(url, { ...init, headers: { ...init.headers, Authorization: 'Bearer ' + token } })
    .catch(() => { throw new Error('เชื่อมต่อ Google Drive ไม่ได้ กรุณาตรวจสอบอินเทอร์เน็ต'); });
  if (res.ok) return res;
  if (res.status === 401) { token = null; throw new Error(EXPIRED); }
  const err = await res.json().then(j => j.error || {}, () => ({}));
  if (init.notFound && res.status === 404) return null;
  if (/exportSizeLimitExceeded|too large/i.test(`${err.errors?.[0]?.reason} ${err.message}`)) {
    throw new Error('เอกสาร Google นี้ใหญ่เกินกว่าที่ Google จะแปลงเป็น PDF ให้ได้ กรุณาบันทึกเป็นไฟล์ Word ไว้ใน Drive แล้วเปิดไฟล์นั้นแทน');
  }
  if (res.status === 403 || res.status === 404) {
    throw new Error('เปิดไฟล์ใน Google Drive ไม่ได้ ไฟล์อาจถูกลบ ถูกย้าย หรือไม่มีสิทธิ์เข้าถึง กรุณาเลือกไฟล์ใหม่จาก Google Drive');
  }
  throw new Error(`Google Drive ขัดข้อง (รหัส ${res.status}) กรุณาลองใหม่อีกครั้ง`);
}

export async function pick() {
  await scripts;
  await new Promise(resolve => gapi.load('picker', resolve));
  const P = google.picker;
  const view = () => new P.DocsView(P.ViewId.DOCS).setMimeTypes(MIME.join(',')).setIncludeFolders(true).setMode(P.DocsViewMode.LIST);
  return new Promise(resolve => {
    new P.PickerBuilder()
      .setTitle('เลือกเอกสารที่จะอ่าน')
      .setLocale('th')
      .addView(view())
      .addView(view().setEnableDrives(true)) // shared drives
      .enableFeature(P.Feature.SUPPORT_DRIVES)
      .setOAuthToken(token)
      .setDeveloperKey(GOOGLE_API_KEY)
      .setAppId(GOOGLE_APP_ID)
      .setCallback(d => {
        if (d[P.Response.ACTION] === P.Action.CANCEL) resolve(null);
        if (d[P.Response.ACTION] !== P.Action.PICKED) return;
        const doc = d[P.Response.DOCUMENTS][0];
        resolve({ id: doc[P.Document.ID], name: doc[P.Document.NAME], mimeType: doc[P.Document.MIME_TYPE] });
      })
      .build()
      .setVisible(true);
  });
}

export async function fetchFile(f) {
  const meta = await (await api(`${FILES}/${f.id}?fields=mimeType,modifiedTime&supportsAllDrives=true`)).json();
  const url = meta.mimeType.startsWith('application/vnd.google-apps.')
    ? `${FILES}/${f.id}/export?mimeType=${encodeURIComponent('application/pdf')}` // Google Docs/Slides → PDF
    : `${FILES}/${f.id}?alt=media&supportsAllDrives=true`;
  return { bytes: await (await api(url)).arrayBuffer(), version: meta.modifiedTime };
}

// Reading positions: one positions.json in the app's hidden Drive folder, shared by all the user's devices
let posId = null;
async function findPositions() {
  const q = encodeURIComponent("name='positions.json'");
  const list = await (await api(`${FILES}?spaces=appDataFolder&q=${q}&fields=files(id)`)).json();
  return (posId = list.files[0]?.id || null);
}

export async function loadPositions() {
  if (!(await findPositions())) return {};
  const res = await api(`${FILES}/${posId}?alt=media`, { notFound: true });
  return res ? res.json() : (posId = null, {});
}

export async function savePositions(map) {
  const body = JSON.stringify(map);
  if (posId || (await findPositions())) {
    const done = await api(`${UPLOAD}/${posId}?uploadType=media`, { method: 'PATCH', headers: { 'Content-Type': 'application/json' }, body, notFound: true });
    if (done) return;
    if (await findPositions()) return savePositions(map); // deleted and made again elsewhere meanwhile
  }
  const b = 'nvda-reader-' + Date.now();
  const meta = JSON.stringify({ name: 'positions.json', parents: ['appDataFolder'] });
  const multipart = `--${b}\r\nContent-Type: application/json; charset=UTF-8\r\n\r\n${meta}\r\n--${b}\r\nContent-Type: application/json\r\n\r\n${body}\r\n--${b}--`;
  const res = await api(`${UPLOAD}?uploadType=multipart&fields=id`, { method: 'POST', headers: { 'Content-Type': `multipart/related; boundary=${b}` }, body: multipart });
  posId = (await res.json()).id;
}

const posOf = d => ({
  name: d.name, driveId: d.driveId, mimeType: d.mimeType, kind: d.kind, version: d.version,
  unit: d.unit, count: d.count, page: d.page, block: d.block, updated: d.updated,
});

// Per document the newer position wins; `reading` (the document on screen) is never moved under the reader.
// Returns the map to upload, whether it changed, and the [id, remote] positions to apply locally.
export function mergePositions(local, remote, reading) {
  const merged = { ...remote }, pull = [];
  let push = false;
  for (const id of new Set([...Object.keys(remote), ...Object.keys(local)])) {
    const l = local[id], r = remote[id];
    if (l && (!r || l.updated > r.updated)) { merged[id] = posOf(l); push = true; }
    else if (r && (!l || r.updated > l.updated) && l !== reading) pull.push([id, posOf(r)]); // known fields only
  }
  return { remote: merged, push, pull };
}
