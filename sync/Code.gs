/**
 * Movement Reset — Google Sheet backend (Apps Script web app).
 *
 * Setup (once):
 * 1. Create a Google Sheet called "Movement Reset log".
 * 2. Extensions → Apps Script. Replace everything with this file.
 * 3. Put your own secret in KEY below (any long random text). Never commit it.
 * 4. Deploy → New deployment → type "Web app":
 *      Execute as: Me    Who has access: Anyone
 *    Copy the web app URL.
 * 5. On each device open once:
 *    https://nikovmartin.github.io/movement-reset-app/movement-reset_1.html#u=<WEB APP URL>&k=<KEY>&d=<device name>
 *
 * Every record (session, level change, test result, ...) becomes one row in the "Log" tab.
 * The app reads the json column; the other columns are there so the sheet is easy to read and filter.
 */
const KEY = 'PASTE-YOUR-SECRET-KEY-HERE';
const SHEET = 'Log';
const HEAD = ['id', 'type', 'date', 'kind', 'minutes', 'device', 'saved', 'summary', 'json'];

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.key || p.key !== KEY) return out_({ ok: false, error: 'bad key' });
  try {
    const sh = sheet_();
    if (p.action === 'add') {
      const recs = JSON.parse(p.data || '[]');
      const lock = LockService.getScriptLock();
      lock.waitLock(20000);
      try {
        const ids = new Set(ids_(sh));
        const rows = [];
        recs.forEach(function (r) {
          if (!r || !r.id || ids.has(String(r.id))) return;
          ids.add(String(r.id));
          rows.push([
            String(r.id), r.type || '', r.date || '', r.kind || '',
            r.secs ? Math.round(r.secs / 60) : (r.mins || ''),
            r.device || '', new Date(), String(r.sum || '').slice(0, 2000), JSON.stringify(r)
          ]);
        });
        if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
      } finally {
        lock.releaseLock();
      }
    }
    return out_({ ok: true, records: all_(sh) });
  } catch (err) {
    return out_({ ok: false, error: String(err) });
  }
}

function sheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.getRange(1, 1, 1, HEAD.length).setValues([HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@'); // ids as text
    sh.getRange('C:C').setNumberFormat('@'); // dates as text (yyyy-mm-dd)
  }
  return sh;
}
function ids_(sh) {
  const n = sh.getLastRow() - 1;
  return n > 0 ? sh.getRange(2, 1, n, 1).getValues().map(function (r) { return String(r[0]); }) : [];
}
function all_(sh) {
  const n = sh.getLastRow() - 1;
  if (n <= 0) return [];
  return sh.getRange(2, 9, n, 1).getValues().map(function (r) {
    try { return JSON.parse(r[0]); } catch (e) { return null; }
  }).filter(Boolean);
}
function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
