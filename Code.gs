// VEX Kit Inventory backend: a small JSON API for the GitHub Pages site.
// Reading is open to anyone. Saving needs the PIN stored in this project's
// Script Properties under the name SAVE_PIN (Project Settings > Script Properties).
const SHEET_ID = '1vzWAZG7e3V8UdEE-q8_y3eA86XE90EDx6UwDnuZZsQI';
const MAX_BAD_PINS = 10;          // wrong PINs allowed ...
const LOCK_SECONDS = 15 * 60;     // ... per 15 minutes, before saving pauses

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'data') return json_(safe_(getData_));
  return ContentService.createTextOutput('VEX Kit Inventory API. Open the website to use the tracker.');
}

function doPost(e) {
  return json_(safe_(function () {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action !== 'save') throw new Error('Unknown request.');
    checkPin_(body.pin);
    return saveCells_(body.list);
  }));
}

function checkPin_(pin) {
  const want = PropertiesService.getScriptProperties().getProperty('SAVE_PIN');
  if (!want) throw err_('Saving is turned off until a SAVE_PIN is set in the Apps Script project.', 'nopin');
  const cache = CacheService.getScriptCache();
  const bad = Number(cache.get('badPins') || 0);
  if (bad >= MAX_BAD_PINS) throw err_('Too many wrong PINs.', 'locked');
  if (String(pin || '') !== String(want)) {
    cache.put('badPins', String(bad + 1), LOCK_SECONDS);
    Utilities.sleep(800);
    throw err_('Wrong PIN.', 'pin');
  }
}

function err_(message, code) {
  const e = new Error(message);
  e.code = code;
  return e;
}

function safe_(fn) {
  try { return fn(); } catch (e) { return { error: String(e && e.message || e), code: e && e.code }; }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getData_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const inv = ss.getSheetByName('Inventory');
  const values = inv.getRange(1, 1, inv.getLastRow(), inv.getLastColumn()).getDisplayValues();
  let tol = 0.05;
  const ks = ss.getSheetByName('Kit Summary');
  if (ks && ks.getLastRow() > 0) {
    ks.getRange(1, 1, ks.getLastRow(), 2).getValues().forEach(function (r) {
      if (String(r[0]).trim() === 'Weight tolerance' && typeof r[1] === 'number') tol = r[1];
    });
  }
  return { values: values, tol: tol };
}

// Only kit-count, spares and total-weight cells can be written.
function saveCells_(list) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const inv = SpreadsheetApp.openById(SHEET_ID).getSheetByName('Inventory');
    const hdr = inv.getRange(1, 1, 1, inv.getLastColumn()).getDisplayValues()[0].map(function (h) { return String(h).trim(); });
    const allowed = {};
    hdr.forEach(function (h, i) {
      if (/^Kit \d+$/.test(h) || h === 'Spares on hand' || h === 'Total weight, all kits (g)') allowed[i + 1] = true;
    });
    const last = inv.getLastRow();
    if (!Array.isArray(list) || list.length > 500) throw new Error('Too many changes at once.');
    list.forEach(function (e) {
      const col = colNum_(e.col), row = Number(e.row), v = e.value;
      if (!allowed[col] || !(row >= 2 && row <= last)) throw new Error('That cell can\'t be edited from this page.');
      if (v !== '' && !(typeof v === 'number' && isFinite(v) && v >= 0 && v < 100000)) throw new Error('Counts must be numbers of 0 or more.');
    });
    list.forEach(function (e) { inv.getRange(Number(e.row), colNum_(e.col)).setValue(e.value); });
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
  return getData_();
}

function colNum_(letters) {
  let n = 0;
  String(letters).toUpperCase().split('').forEach(function (c) { n = n * 26 + (c.charCodeAt(0) - 64); });
  return n;
}
