/**
 * Patient 360 survey – Google Apps Script backend.
 *
 * - Saves every survey submission (index.html) as a row in the "Responses" sheet.
 * - Returns the rows to the control page (admin.html) when it sends the right admin key.
 *   Only scores, role, time and a "has comment" flag are returned: names and comment
 *   text stay in the sheet.
 *
 * Setup (once):
 * 1. Create a Google Sheet, then Extensions > Apps Script. Paste this file as Code.gs.
 * 2. Project Settings (gear) > Script properties > Add property:
 *      ADMIN_KEY = a long private password for the control page.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 * 4. Copy the Web app URL (ends with /exec) into APPS_SCRIPT_URL in BOTH
 *    index.html and admin.html.
 * After editing this code later: Deploy > Manage deployments > Edit > Version: New version.
 */

const SHEET_NAME = 'Responses';
const ITEMS = ['overall', 'login', 'clarity', 'alerts', 'ai', 'recs', 'lang', 'speed'];
const HEADERS = ['Timestamp', 'NPS (0-10)', 'Overall experience', 'Ease of sign-in',
  'Clarity of results', 'Critical alerts', 'AI explanation', 'Recommended tests',
  'Arabic / English', 'Speed and stability', 'Role', 'Name or branch',
  'Data looked wrong', 'Improve or add'];

function doPost(e) {
  let d;
  try {
    d = JSON.parse((e && e.postData && e.postData.contents) || '{}');
  } catch (err) {
    return json_({ error: 'bad request' });
  }

  if (d.action === 'stats') return stats_(d.key);

  if (d.hp) return json_({ ok: true }); // bot trap filled in: pretend success, save nothing

  const nps = int_(d.nps, 0, 10);
  const overall = int_(d.overall, 1, 5);
  if (nps === '' || overall === '') return json_({ error: 'missing required answers' });

  const row = [new Date(), nps]
    .concat(ITEMS.map(function (k) { return int_(d[k], 1, 5); }))
    .concat([text_(d.role, 40), text_(d.who, 50), text_(d.wrong, 1000), text_(d.improve, 1000)]);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    sheet_().appendRow(row);
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

function doGet() {
  return ContentService.createTextOutput('Patient 360 survey endpoint is running.');
}

function stats_(key) {
  const want = PropertiesService.getScriptProperties().getProperty('ADMIN_KEY');
  if (!want || String(key || '') !== want) return json_({ error: 'unauthorized' });

  const rows = sheet_().getDataRange().getValues().slice(1)
    .filter(function (r) { return r[0] instanceof Date; })
    .map(function (r) {
      // [time, nps, 8 item scores..., role, hasComment]
      return [r[0].toISOString(), num_(r[1])]
        .concat(ITEMS.map(function (k, i) { return num_(r[2 + i]); }))
        .concat([String(r[10] || ''), (String(r[12] || '').trim() || String(r[13] || '').trim()) ? 1 : 0]);
    });
  return json_({ generated: new Date().toISOString(), rows: rows });
}

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function int_(v, lo, hi) {
  const n = Number(v);
  return (v !== '' && v !== null && Number.isInteger(n) && n >= lo && n <= hi) ? n : '';
}

function num_(v) {
  return (v === '' || v === null || v === undefined) ? null : Number(v);
}

function text_(v, max) {
  let s = String(v == null ? '' : v).trim().slice(0, max);
  if (/^[=+\-@]/.test(s)) s = "'" + s; // stop the sheet treating text as a formula
  return s;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
