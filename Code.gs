// VEX Kit Inventory backend. Serves the tracker page and a small JSON API
// that the GitHub Pages site uses to read and write the "Inventory" tab.
const SHEET_ID = '1vzWAZG7e3V8UdEE-q8_y3eA86XE90EDx6UwDnuZZsQI';

function doGet(e) {
  if (e && e.parameter && e.parameter.api === 'data') return json_(safe_(getData));
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('VEX Kit Inventory')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function doPost(e) {
  return json_(safe_(function () {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.action !== 'save') throw new Error('Unknown request.');
    return saveCells(body.list);
  }));
}

function safe_(fn) {
  try { return fn(); } catch (err) { return { error: String(err && err.message || err) }; }
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function getData() {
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

// Only kit-count, spares and total-weight cells can be written from the page.
function saveCells(list) {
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
  return getData();
}

function colNum_(letters) {
  let n = 0;
  String(letters).toUpperCase().split('').forEach(function (c) { n = n * 26 + (c.charCodeAt(0) - 64); });
  return n;
}
