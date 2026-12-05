/**
 * Rent Home BD — rent collection, flat expenses, bills & photos, invoices (Google Apps Script web app).
 * Data lives in this Google Sheet (tab "RentData"). Every change is also written to the "History" tab,
 * so any save or delete can be undone from the app (More → Undo & history).
 * PDFs and Excel files you create are also saved in your Google Drive, folder "Rent Home BD files".
 * Bill and expense photos go to "Rent Home BD files" → "Bills & photos" → flat → month.
 */

// 1) CHANGE THIS PIN before you deploy. Use 6 digits or more. The app asks for it before showing anything.
const APP_PIN = 'CHANGE-ME';

const SHEET_NAME = 'RentData';
const HISTORY_NAME = 'History';
const FOLDER_NAME = 'Rent Home BD files';
const PHOTO_FOLDER = 'Bills & photos';
const ID_RULE = /^(cfg|(t|fl):[A-Za-z0-9_-]{1,40}|(c|f|x):\d{4}-\d{2}|i:\d{1,8})$/;

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Rent Home BD')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

/* For the installed app (Dul-Rent Home BD on GitHub): it calls this script through doPost.
   Every action still needs the PIN, except checkPin and getRev. */
function doPost(e) {
  let out;
  try {
    const req = JSON.parse(e.postData.contents);
    const fns = { checkPin: checkPin, getAll: getAll, getRev: getRev, saveDocs: saveDocs, getHistory: getHistory, undoBatch: undoBatch,
                  backupNow: backupNow, saveFile: saveFile, savePhoto: savePhoto, deletePhoto: deletePhoto };
    const f = fns[req.fn];
    if (!f) throw new Error('Unknown action');
    const r = f.apply(null, req.args || []);
    out = { ok: r === undefined ? null : r };
  } catch (err) { out = { err: err.message }; }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// 2) RUN THIS ONCE from the editor (choose "setup" at the top, then Run). It copies your flats, tenants, bills and October spends into the sheet.
function setup() {
  const sh = sheet_();
  if (sh.getLastRow() > 1) { Logger.log('Already set up: the sheet has data, nothing was changed.'); return; }
  const ids = Object.keys(SEED).sort();
  const now = new Date().toISOString();
  sh.getRange(2, 1, ids.length, 3).setValues(ids.map(id => [id, JSON.stringify(SEED[id]), now]));
  history_();
  folder_();
  bump_();
  Logger.log('Done: copied ' + ids.length + ' records into the sheet.');
}

/* ---------- called by the page ---------- */

function checkPin(pin) { return String(pin || '') === String(APP_PIN); }

function getAll(pin) {
  guard_(pin);
  const values = sheet_().getDataRange().getValues();
  const docs = {};
  for (let i = 1; i < values.length; i++) {
    const id = String(values[i][0] || ''), json = String(values[i][1] || '');
    if (!id || !json) continue;
    try { docs[id] = JSON.parse(json); } catch (e) { /* skip a damaged row */ }
  }
  return JSON.stringify({ docs: docs, rev: rev_() });
}

function getRev() { return rev_(); }

/** changes: JSON array of [id, data] pairs; data null deletes that record. */
function saveDocs(pin, changesJson, label) {
  guard_(pin);
  const changes = JSON.parse(changesJson);
  if (!Array.isArray(changes) || changes.length > 500) throw new Error('Bad request');
  changes.forEach(c => { if (!ID_RULE.test(String(c[0]))) throw new Error('Bad record id ' + c[0]); });
  return withLock_(() => JSON.stringify(apply_(changes, String(label || 'Change').slice(0, 120))));
}

function getHistory(pin) {
  guard_(pin);
  const h = history_(), last = h.getLastRow();
  if (last < 2) return JSON.stringify([]);
  const start = Math.max(2, last - 1500);
  const rows = h.getRange(start, 1, last - start + 1, 4).getValues();
  const batches = [], byId = {};
  rows.forEach(r => {
    const b = String(r[0]);
    if (!byId[b]) { byId[b] = { batch: b, time: String(r[1]), label: String(r[2]), count: 0 }; batches.push(byId[b]); }
    byId[b].count++;
  });
  return JSON.stringify(batches.slice(-40).reverse());
}

function undoBatch(pin, batch) {
  guard_(pin);
  return withLock_(() => {
    const h = history_(), last = h.getLastRow();
    if (last < 2) throw new Error('Nothing to undo');
    const rows = h.getRange(2, 1, last - 1, 6).getValues().filter(r => String(r[0]) === String(batch));
    if (!rows.length) throw new Error('That change is no longer in the history');
    const changes = rows.slice().reverse().map(r => [String(r[3]), r[4] === '' ? null : JSON.parse(String(r[4]))]);
    return JSON.stringify(apply_(changes, 'Undo: ' + String(rows[0][2])));
  });
}

function backupNow(pin) {
  guard_(pin);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const name = 'Backup ' + Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH-mm');
  sheet_().copyTo(ss).setName(name);
  return name;
}

/** Saves a file made in the app (PDF invoice or Excel export) to Google Drive and returns its link. */
function saveFile(pin, name, mime, base64) {
  guard_(pin);
  if (!/^(application\/pdf|application\/vnd\.openxmlformats-officedocument\.spreadsheetml\.sheet)$/.test(String(mime))) throw new Error('Bad file type');
  const blob = Utilities.newBlob(Utilities.base64Decode(String(base64)), mime, String(name).replace(/[\\/:*?"<>|]/g, '-').slice(0, 120));
  const file = folder_().createFile(blob);
  return JSON.stringify({ url: file.getUrl(), id: file.getId(), name: file.getName() });
}

/** Saves a bill / expense photo for a flat and month in Google Drive and returns its link. */
function savePhoto(pin, flatName, ym, name, base64) {
  guard_(pin);
  if (!/^\d{4}-\d{2}$/.test(String(ym))) throw new Error('Bad month');
  const clean = v => String(v || '').replace(/[\\/:*?"<>|]/g, '-').trim().slice(0, 80);
  const month = sub_(sub_(sub_(folder_(), PHOTO_FOLDER), clean(flatName) || 'Flat'), String(ym));
  const blob = Utilities.newBlob(Utilities.base64Decode(String(base64)), 'image/jpeg', 'RHB ' + (clean(name) || 'photo') + '.jpg');
  const file = month.createFile(blob);
  return JSON.stringify({ url: file.getUrl(), id: file.getId(), name: file.getName() });
}

/** Moves a photo made by this app to the Drive bin (only files whose name starts with "RHB "). */
function deletePhoto(pin, id) {
  guard_(pin);
  const f = DriveApp.getFileById(String(id));
  if (!/^RHB /.test(f.getName())) throw new Error('That file was not made by Rent Home BD');
  f.setTrashed(true);
  return true;
}

/* ---------- helpers ---------- */

function sub_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function apply_(changes, label) {
  const sh = sheet_(), last = sh.getLastRow();
  const vals = last > 1 ? sh.getRange(2, 1, last - 1, 2).getValues() : [];
  const ids = vals.map(r => String(r[0]));
  const now = new Date().toISOString(), batch = Utilities.getUuid().slice(0, 8);
  const hist = [], toDelete = [], seen = {};
  changes.forEach(c => {
    const id = String(c[0]);
    if (seen[id]) return; seen[id] = true;
    const i = ids.indexOf(id);
    const before = i >= 0 ? String(vals[i][1]) : '';
    const after = c[1] === null ? '' : JSON.stringify(c[1]);
    if (before === after) return;
    hist.push([batch, now, label, id, before, after]);
    if (c[1] === null) { if (i >= 0) toDelete.push(i + 2); return; }
    const row = [id, after, now];
    if (i >= 0) sh.getRange(i + 2, 1, 1, 3).setValues([row]);
    else { sh.getRange(sh.getLastRow() + 1, 1, 1, 3).setValues([row]); ids.push(id); vals.push([id, after]); }
  });
  toDelete.sort((a, b) => b - a).forEach(r => sh.deleteRow(r));
  if (hist.length) {
    const h = history_();
    h.getRange(h.getLastRow() + 1, 1, hist.length, 6).setValues(hist);
    if (h.getLastRow() > 20000) h.deleteRows(2, 5000);
  }
  return { rev: bump_(), batch: hist.length ? batch : null, changed: hist.length };
}

function guard_(pin) { if (!checkPin(pin)) throw new Error('PIN incorrect'); }

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.getRange(1, 1, 1, 3).setValues([['id', 'data', 'updated']]);
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function history_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let h = ss.getSheetByName(HISTORY_NAME);
  if (!h) {
    h = ss.insertSheet(HISTORY_NAME);
    h.getRange(1, 1, 1, 6).setValues([['change', 'time', 'what', 'record', 'before', 'after']]);
    h.getRange('A:D').setNumberFormat('@');
  }
  return h;
}

function folder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function rev_() { return Number(PropertiesService.getScriptProperties().getProperty('rev') || '0'); }

function bump_() {
  const r = rev_() + 1;
  PropertiesService.getScriptProperties().setProperty('rev', String(r));
  return r;
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}
