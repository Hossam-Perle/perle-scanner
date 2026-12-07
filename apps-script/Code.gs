/**
 * Perle Stock Scanner — check devices IN / OUT by scanning their QR stickers.
 * Backend for https://hossam-perle.github.io/perle-scanner/ , bound to "Perle Asset Register v2".
 *
 * Sign-in: Google accounts @perle.ai only. If the People tab, column B ("Team Email"),
 * lists any email addresses, only those accounts may use the scanner.
 *
 * Tabs it uses:
 *   Assets     — register (A: Asset ID, B: Type, C: Status, G: Assigned To, K: Last Movement, L: Done By)
 *   People     — A: people who receive devices, B: team emails allowed to scan (optional)
 *   Movements  — one row per device per IN/OUT
 */

const ASSETS = 'Assets';
const PEOPLE = 'People';
const MOVES = 'Movements';
const COL = { id: 1, type: 2, status: 3, assigned: 7, lastMove: 11, doneBy: 12 };   // 1-based columns in Assets
const STATUS_IN = 'In Stock';
const STATUS_OUT = 'In Use';
const CLIENT_ID = '1041608342002-7f3mjhrkfdcrn7bo350jr9eme2925a6t.apps.googleusercontent.com';
const DOMAIN = 'perle.ai';
const SCANNER_URL = 'https://hossam-perle.github.io/perle-scanner/';

function doGet() {
  return HtmlService.createHtmlOutput(
    '<p style="font-family:sans-serif">Open the scanner here: <a href="' + SCANNER_URL + '" target="_top">' + SCANNER_URL + '</a></p>');
}

/** API for the scanner page. Body (text/plain JSON): { idToken, action: 'init' | 'save', ...save fields } */
function doPost(e) {
  const out = obj => ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
  try {
    const req = JSON.parse(e.postData.contents || '{}');
    const user = verifyUser_(req.idToken);
    setup_();
    if (req.action === 'init') return out({ ok: true, data: Object.assign(getInitData_(), { user }) });
    if (req.action === 'save') return out({ ok: true, data: saveBatch_(req, user) });
    return out({ ok: false, error: 'Unknown action' });
  } catch (err) {
    return out({ ok: false, error: err.message, auth: !!err.auth });
  }
}

/** Checks the Google sign-in token and returns { email, name }. */
function verifyUser_(idToken) {
  const fail = msg => { const e = new Error(msg); e.auth = true; throw e; };
  if (!idToken) fail('Please sign in with your Perle Google account.');
  const cache = CacheService.getScriptCache();
  const key = 'tok_' + Utilities.base64EncodeWebSafe(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, idToken)).slice(0, 40);
  let info = JSON.parse(cache.get(key) || 'null');
  if (!info) {
    const res = UrlFetchApp.fetch('https://oauth2.googleapis.com/tokeninfo?id_token=' + encodeURIComponent(idToken),
      { muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) fail('Your sign-in expired. Please sign in again.');
    info = JSON.parse(res.getContentText());
    if (info.aud !== CLIENT_ID) fail('Sign-in was not made for this app.');
    if (info.hd !== DOMAIN || String(info.email_verified) !== 'true') fail('Use your @' + DOMAIN + ' Google account.');
    cache.put(key, JSON.stringify(info), 600);
  }
  if (Number(info.exp) * 1000 < Date.now()) fail('Your sign-in expired. Please sign in again.');
  const email = String(info.email).toLowerCase();
  const allowed = teamEmails_();
  if (allowed.length && allowed.indexOf(email) < 0) fail(email + ' is not on the scanner team list.');
  return { email, name: info.name || email };
}

function teamEmails_() {
  const p = SpreadsheetApp.getActive().getSheetByName(PEOPLE);
  if (!p) return [];
  return p.getRange('B2:B').getValues().map(r => String(r[0]).trim().toLowerCase()).filter(v => v.indexOf('@') > 0);
}

/** Creates/updates the helper tabs and columns. Safe to run again. */
function setup_() {
  const ss = SpreadsheetApp.getActive();
  const head = r => r.setFontWeight('bold').setBackground('#E94A33').setFontColor('#FFFFFF');
  let p = ss.getSheetByName(PEOPLE);
  if (!p) {
    p = ss.insertSheet(PEOPLE);
    head(p.getRange('A1').setValue('Name'));
    p.setColumnWidths(1, 2, 220);
  }
  if (p.getRange('B1').getValue() !== 'Team Email') {
    head(p.getRange('B1').setValue('Team Email'));
    p.getRange('D1').setValue('A: people who receive devices. B: Perle emails allowed to scan (leave empty to allow every @perle.ai account).')
      .setFontStyle('italic').setFontColor('#666666');
  }
  if (!ss.getSheetByName(MOVES)) {
    const m = ss.insertSheet(MOVES);
    const h = ['Timestamp', 'Batch', 'Asset ID', 'Type', 'Direction', 'To / From', 'Previous Status', 'Done By', 'Account', 'Note'];
    head(m.getRange(1, 1, 1, h.length).setValues([h]));
    m.setFrozenRows(1);
    m.getRange('A:A').setNumberFormat('yyyy-mm-dd hh:mm');
    m.setColumnWidths(1, h.length, 130);
  }
  const a = ss.getSheetByName(ASSETS);
  if (!a.getRange(1, COL.lastMove).getValue()) {
    head(a.getRange(1, COL.lastMove, 1, 2).setValues([['Last Movement', 'Done By']]));
    a.setColumnWidth(COL.lastMove, 220);
    a.setColumnWidth(COL.doneBy, 160);
  }
}

/** Data the page needs on load: people + a snapshot of every asset. */
function getInitData_() {
  const ss = SpreadsheetApp.getActive();
  const people = ss.getSheetByName(PEOPLE).getRange('A2:A').getValues()
    .map(r => String(r[0]).trim()).filter(Boolean);
  const sh = ss.getSheetByName(ASSETS);
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, 1, last - 1, COL.assigned).getValues() : [];
  const assets = {};
  rows.forEach(r => {
    const id = String(r[COL.id - 1]).trim();
    if (id) assets[id] = { type: r[COL.type - 1], status: r[COL.status - 1], assigned: r[COL.assigned - 1] };
  });
  return { people, assets };
}

/**
 * Saves one batch.
 * @param {{direction:'IN'|'OUT', ids:string[], person:string, note:string}} req
 * @param {{email:string, name:string}} user  the signed-in team member
 */
function saveBatch_(req, user) {
  if (!req || !Array.isArray(req.ids) || !req.ids.length) throw new Error('No items scanned.');
  const dir = req.direction === 'OUT' ? 'OUT' : 'IN';
  const person = String(req.person || '').trim();
  if (dir === 'OUT' && !person) throw new Error('Pick who the items are going to.');

  const lock = LockService.getDocumentLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActive();
    const sh = ss.getSheetByName(ASSETS);
    const last = sh.getLastRow();
    const ids = sh.getRange(2, COL.id, last - 1, 1).getValues().map(r => String(r[0]).trim());
    const data = sh.getRange(2, 1, last - 1, COL.assigned).getValues();
    const now = new Date();
    const tz = ss.getSpreadsheetTimeZone();
    const batch = Utilities.formatDate(now, tz, 'yyMMdd-HHmmss');
    const stamp = Utilities.formatDate(now, tz, 'yyyy-MM-dd HH:mm');
    const log = [], results = [];

    [...new Set(req.ids.map(s => String(s).trim()))].forEach(id => {
      const i = ids.indexOf(id);
      if (i < 0) { results.push({ id, ok: false, msg: 'Not in the register' }); return; }
      const row = i + 2;
      const prevStatus = data[i][COL.status - 1];
      const prevWith = data[i][COL.assigned - 1];
      let warn = '';
      if (dir === 'OUT' && prevStatus === STATUS_OUT && prevWith && prevWith !== person) warn = 'Was with ' + prevWith;
      if (dir === 'IN' && prevStatus === STATUS_IN) warn = 'Was already in stock';
      sh.getRange(row, COL.status).setValue(dir === 'OUT' ? STATUS_OUT : STATUS_IN);
      sh.getRange(row, COL.assigned).setValue(dir === 'OUT' ? person : '');
      sh.getRange(row, COL.lastMove, 1, 2).setValues([[
        (dir === 'OUT' ? 'OUT to ' + person : 'IN' + (prevWith ? ' from ' + prevWith : '')) + ' · ' + stamp, user.name]]);
      log.push([now, batch, id, data[i][COL.type - 1], dir,
        dir === 'OUT' ? person : (prevWith || ''), prevStatus, user.name, user.email, req.note || '']);
      results.push({ id, ok: true, msg: warn });
    });

    if (log.length) {
      const m = ss.getSheetByName(MOVES);
      m.getRange(m.getLastRow() + 1, 1, log.length, log[0].length).setValues(log);
    }
    return { batch, saved: log.length, results };
  } finally {
    lock.releaseLock();
  }
}

/** Run this once from the Apps Script editor (Run ▶) to grant the script its permissions. */
function authorize() {
  UrlFetchApp.fetch('https://www.google.com');
  SpreadsheetApp.getActive();
  setup_();
}
