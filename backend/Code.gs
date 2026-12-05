/**
 * Sky AQI photo logger – backend (Google Apps Script)
 *
 * Receives photos from the web app (webapp/index.html), saves each image to
 * Google Drive and appends one row per photo to a Google Sheet.
 *
 * Setup:
 *   1. script.google.com → New project → paste this file → Save
 *   2. Run `setup` once (allow Drive + Sheets permissions)
 *      → Execution log shows the folder, the sheet and the TOKEN
 *   3. Deploy → New deployment → type: Web app
 *        Execute as: Me
 *        Who has access: Anyone            (not "Anyone with Google account")
 *      Copy the Web app URL (ends in /exec)
 *   4. Put the URL and TOKEN into BACKEND_URL / BACKEND_TOKEN in webapp/index.html
 *
 * After editing this file: Deploy → Manage deployments → Edit → New version.
 * (Editing the existing deployment keeps the same URL.)
 */

const HEADERS = [
  'received_at', 'photo_id', 'session_id', 'shot_in_session',
  'capture_time_utc', 'capture_time_local',
  'site', 'direction', 'weather', 'visibility_level', 'sun_position', 'farthest_landmark', 'notes',
  'latitude', 'longitude', 'gps_accuracy_m', 'altitude_m', 'gps_age_s',
  'compass_heading_deg', 'device_tilt_deg',
  'collector', 'phone_model', 'user_agent',
  'camera_label', 'width', 'height', 'format', 'bytes',
  'exposure_locked', 'focus_locked', 'wb_locked', 'camera_settings',
  'sky_clipped_pct', 'mean_brightness',
  'file_name', 'file_url', 'app_version',
  // Added Dec 2026 (photos picked from the iPhone library / Camera): where time and GPS came from.
  'time_source', 'gps_source', 'original_mime', 'drive_file_id'
];

// One row per session, in the same columns as the original hand-filled
// "Sky AQI sessions" sheet (Oct 2026), so old and new sessions sit together.
const SESSION_HEADERS = [
  'timestamp', 'session_id', 'date', 'time', 'site', 'sky_condition', 'visibility_level',
  'farthest_landmark', 'sun_position', 'image_names', 'description', 'notes'
];
const SITE_CODES = { 'Main viewpoint': 'viewpoint', 'Imadol home': 'imadol', 'Dhulikhel': 'dhulikhel', 'Other': 'other' };

function setup() {
  const props = PropertiesService.getScriptProperties();
  if (props.getProperty('ROOT_ID')) {
    Logger.log('Already set up.');
    logInfo_();
    return;
  }
  const root = DriveApp.createFolder('Sky AQI Photos');
  const photos = root.createFolder('photos');
  const ss = SpreadsheetApp.create('Sky Photo Log');
  DriveApp.getFileById(ss.getId()).moveTo(root);
  const sh = ss.getSheets()[0];
  sh.setName('Photos');
  sh.appendRow(HEADERS);
  sh.setFrozenRows(1);

  props.setProperties({
    ROOT_ID: root.getId(),
    PHOTO_ID: photos.getId(),
    SHEET_ID: ss.getId(),
    TOKEN: Utilities.getUuid().slice(0, 8)
  });
  logInfo_();
}

function logInfo_() {
  const p = PropertiesService.getScriptProperties().getProperties();
  Logger.log('Drive folder: https://drive.google.com/drive/folders/' + p.ROOT_ID);
  Logger.log('Sheet:        https://docs.google.com/spreadsheets/d/' + p.SHEET_ID);
  Logger.log('TOKEN:        ' + p.TOKEN);
}

// Health check, and the JSONP check the app uses:
// is the token right, and did this photo arrive?
function doGet(e) {
  const q = (e && e.parameter) || {};
  if (!q.callback) return json_({ ok: true, msg: 'Sky AQI photo backend is running.' });

  const cb = String(q.callback).replace(/[^\w.$]/g, '');
  let out;
  try {
    const p = PropertiesService.getScriptProperties().getProperties();
    if (!p.TOKEN || q.token !== p.TOKEN) {
      out = { ok: false, error: 'Bad token' };
    } else if (q.action === 'start') {
      out = startUpload_(p, q);
    } else if (q.id) {
      out = { ok: true, found: !!findRow_(p, String(q.id)) };
    } else {
      out = { ok: true };
    }
  } catch (err) {
    out = { ok: false, error: String(err) };
  }
  return ContentService.createTextOutput(cb + '(' + JSON.stringify(out) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const p = PropertiesService.getScriptProperties().getProperties();
    const d = JSON.parse(e.postData.contents);
    if (!p.TOKEN || d.token !== p.TOKEN) return json_({ ok: false, error: 'Bad token' });

    const m = d.meta || {};
    if (!m.photo_id || (!d.image && !d.file_id)) return json_({ ok: false, error: 'Missing data' });

    lock.waitLock(20000);
    // Already saved (the app retried after a lost reply)? Report success.
    if (findRow_(p, m.photo_id)) return json_({ ok: true, duplicate: true });

    const name = String(m.file_name || m.photo_id).replace(/[^\w.-]/g, '_');
    let file;
    if (d.file_id) {
      // The phone already sent the photo straight to Drive (startUpload_); check it landed in our folder.
      file = DriveApp.getFileById(d.file_id);
      const parents = file.getParents();
      let ours = false;
      while (parents.hasNext()) if (parents.next().getId() === p.PHOTO_ID) ours = true;
      if (!ours) return json_({ ok: false, error: 'File is not in the photos folder' });
      m.drive_file_id = d.file_id;
      m.bytes = file.getSize();
    } else {
      const isPng = m.format === 'png';
      file = DriveApp.getFolderById(p.PHOTO_ID).createFile(
        Utilities.newBlob(Utilities.base64Decode(d.image), isPng ? 'image/png' : 'image/jpeg', name));
    }

    const sh = SpreadsheetApp.openById(p.SHEET_ID).getSheetByName('Photos');
    // New columns are only ever added at the end, so older rows stay aligned.
    if (sh.getLastColumn() < HEADERS.length) sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
    const row = HEADERS.map(h => {
      switch (h) {
        case 'received_at': return new Date();
        case 'file_name': return name;
        case 'file_url': return file.getUrl();
        case 'camera_settings': return JSON.stringify(m[h] || '');
        default: return m[h] === undefined || m[h] === null ? '' : m[h];
      }
    });
    sh.appendRow(row);
    upsertSession_(p, m, name);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

// Large photos (ProRAW is 50-70 MB) are too big for a web-app POST, so the
// phone uploads them straight to Drive: this opens a resumable upload in the
// photos folder and hands the phone the one-time upload URL.
function startUpload_(p, q) {
  const size = Number(q.size);
  if (!(size > 0) || size > 200 * 1024 * 1024) return { ok: false, error: 'Bad file size' };
  const name = String(q.name || 'photo').replace(/[^\w.-]/g, '_');
  const mime = /^[\w.+-]+\/[\w.+-]+$/.test(q.mime || '') ? q.mime : 'application/octet-stream';
  const headers = {
    Authorization: 'Bearer ' + ScriptApp.getOAuthToken(),
    'X-Upload-Content-Type': mime,
    'X-Upload-Content-Length': String(size),
  };
  // Drive only lets the browser use the upload URL if the session was opened for its origin.
  if (/^https:\/\/[\w.-]+(:\d+)?$/.test(q.origin || '')) headers.Origin = q.origin;
  const res = UrlFetchApp.fetch('https://www.googleapis.com/upload/drive/v3/files?uploadType=resumable&fields=id', {
    method: 'post', contentType: 'application/json; charset=UTF-8', headers,
    payload: JSON.stringify({ name, mimeType: mime, parents: [p.PHOTO_ID] }), muteHttpExceptions: true,
  });
  const url = res.getHeaders().Location || res.getHeaders().location;
  if (res.getResponseCode() !== 200 || !url) return { ok: false, error: 'Drive refused the upload (' + res.getResponseCode() + ')' };
  return { ok: true, uploadUrl: url };
}

// Used by Drive API calls above; DriveApp.getStorageUsed keeps the full Drive scope requested.
function keepDriveScope_() { DriveApp.getStorageUsed(); }

// Add the session to the Sessions tab on its first photo; later photos only
// add their file name to image_names.
function upsertSession_(p, m, fileName) {
  const ss = SpreadsheetApp.openById(p.SHEET_ID);
  const sh = ss.getSheetByName('Sessions');
  if (!sh || !m.session_id) return;
  const hit = sh.getRange(1, 2, Math.max(sh.getLastRow(), 1), 1)
    .createTextFinder(String(m.session_id)).matchEntireCell(true).findNext();
  if (hit) {
    const cell = sh.getRange(hit.getRow(), SESSION_HEADERS.indexOf('image_names') + 1);
    const names = String(cell.getValue() || '');
    cell.setValue(names ? names + ', ' + fileName : fileName);
    return;
  }
  const local = String(m.capture_time_local || ''); // "2026-12-05 08:12:44" Nepal time
  sh.appendRow([
    local ? local.replace(' ', 'T') + '+05:45' : new Date(),
    m.session_id, local.slice(0, 10), local.slice(11, 16).replace(/^0/, ''),
    SITE_CODES[m.site] || String(m.site || '').toLowerCase(),
    String(m.weather || '').toLowerCase(), m.visibility_level || '',
    m.farthest_landmark || '', m.sun_position || '', fileName, '', m.notes || ''
  ]);
}

/**
 * One-off: copy the hand-filled "Sky AQI sessions" sheet (Oct-Nov 2026) into
 * this log: Sessions rows, the Landmarks tab, and the Summary tab with its
 * formulas. Safe to run twice (skips sessions already present).
 */
const OLD_SHEET_ID = '1L3MXG3b3HmvNLjjfMGHtVin1O5zbXzOZV_6LzrtqxXA';
function importOldSessions() {
  const p = PropertiesService.getScriptProperties().getProperties();
  const ss = SpreadsheetApp.openById(p.SHEET_ID);
  const old = SpreadsheetApp.openById(OLD_SHEET_ID);

  // Sessions
  let sh = ss.getSheetByName('Sessions');
  if (!sh) { sh = ss.insertSheet('Sessions', 0); sh.appendRow(SESSION_HEADERS); sh.setFrozenRows(1); }
  const have = new Set(sh.getRange(1, 2, Math.max(sh.getLastRow(), 1), 1).getDisplayValues().map(r => r[0]));
  const rows = old.getSheetByName('Sessions').getDataRange().getValues().slice(1)
    .filter(r => r[1] && !have.has(String(r[1])));
  if (rows.length) sh.getRange(sh.getLastRow() + 1, 1, rows.length, SESSION_HEADERS.length)
    .setValues(rows.map(r => r.slice(0, SESSION_HEADERS.length)));
  Logger.log('Copied ' + rows.length + ' sessions.');

  // Landmarks and Summary: copy contents (Summary keeps its formulas).
  ['Landmarks', 'Summary'].forEach(name => {
    const src = old.getSheetByName(name);
    if (!src || ss.getSheetByName(name)) return;
    const dst = ss.insertSheet(name);
    const r = src.getDataRange();
    const formulas = r.getFormulas(), values = r.getValues();
    dst.getRange(1, 1, values.length, values[0].length)
      .setValues(values.map((row, i) => row.map((v, j) => formulas[i][j] || v)));
    Logger.log('Copied tab ' + name + '.');
  });
  // The photo tab was first created as "photos" with fewer columns (it held no data yet).
  const photos = ss.getSheetByName('Photos') || ss.getSheetByName('photos');
  photos.setName('Photos');
  if (photos.getLastRow() <= 1) photos.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]);
  else Logger.log('Photos tab already has data; header left unchanged.');
}

function findRow_(p, id) {
  const sh = SpreadsheetApp.openById(p.SHEET_ID).getSheetByName('Photos');
  return sh.getRange(1, 2, Math.max(sh.getLastRow(), 1), 1)
    .createTextFinder(id).matchEntireCell(true).findNext();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
