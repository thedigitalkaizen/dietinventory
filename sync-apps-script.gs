/**
 * Diet Pantry: sync backend (runs on YOUR Google account, free).
 *
 * SETUP (once, ~2 minutes):
 *  1. In the app: Settings → Sync → tap "New key" and copy it.
 *  2. Create a new Google Sheet. Menu: Extensions → Apps Script.
 *  3. Delete the sample code, paste this whole file, and put your key below. Save.
 *  4. Deploy → New deployment → type "Web app".
 *       Execute as: Me      Who has access: Anyone
 *     Click Deploy and allow access (Google will warn it's unverified because you wrote it; that's expected).
 *  5. Copy the Web app URL (ends in /exec), paste it in the app with the same key, tap Save, then Sync now.
 *  6. On your other device, enter the same URL + key and tap Sync now.
 *
 * WHAT IT STORES: one JSON file "diet-pantry-sync.json" in your Google Drive (the full app data, minus photos),
 * plus a readable "Purchases" tab in this Sheet. Anyone without the key gets an error.
 * If you edit this code later: Deploy → Manage deployments → edit → Version: New version (keeps the same URL).
 */
const KEY = 'PASTE-YOUR-KEY-HERE';

function doPost(e) {
  let body;
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out_({ error: 'bad request' }); }
  if (!body || body.key !== KEY || KEY === 'PASTE-YOUR-KEY-HERE') return out_({ error: 'wrong key' });

  if (body.action === 'get') {
    const f = file_(false);
    return out_({ ok: true, data: f ? JSON.parse(f.getBlob().getDataAsString() || 'null') : null });
  }
  if (body.action === 'put' && body.data) {
    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const f = file_(true), cur = JSON.parse(f.getBlob().getDataAsString() || 'null');
      if (cur && (cur.updatedAt || 0) > (body.data.updatedAt || 0)) return out_({ ok: true, stale: true, data: cur });
      f.setContent(JSON.stringify(body.data));
      mirrorPurchases_(body.data);
      return out_({ ok: true });
    } finally { lock.releaseLock(); }
  }
  return out_({ error: 'unknown action' });
}

function doGet() { return out_({ ok: true, app: 'Diet Pantry sync', note: 'Use the app to sync.' }); }

function file_(create) {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FILE_ID');
  if (id) { try { return DriveApp.getFileById(id); } catch (err) { /* deleted: recreate */ } }
  if (!create) return null;
  const f = DriveApp.createFile('diet-pantry-sync.json', 'null', 'application/json');
  props.setProperty('FILE_ID', f.getId());
  return f;
}

function mirrorPurchases_(data) {
  try {
    const ss = SpreadsheetApp.getActive(); if (!ss) return;
    const sh = ss.getSheetByName('Purchases') || ss.insertSheet('Purchases');
    const rows = (data.buys || []).slice().sort((a, b) => (b.date || '').localeCompare(a.date || ''))
      .map(b => [b.date, b.name, b.cat, b.qty, b.unit, b.price]);
    sh.clearContents();
    sh.getRange(1, 1, 1, 6).setValues([['Date', 'Item', 'Category', 'Qty', 'Unit', 'Price (₹)']]).setFontWeight('bold');
    if (rows.length) sh.getRange(2, 1, rows.length, 6).setValues(rows);
  } catch (err) { /* the Sheet view is optional */ }
}

function out_(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
