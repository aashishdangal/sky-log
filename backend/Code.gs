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
  'site', 'direction', 'weather', 'farthest_landmark', 'notes',
  'latitude', 'longitude', 'gps_accuracy_m', 'altitude_m', 'gps_age_s',
  'compass_heading_deg', 'device_tilt_deg',
  'collector', 'phone_model', 'user_agent',
  'camera_label', 'width', 'height', 'format', 'bytes',
  'exposure_locked', 'focus_locked', 'wb_locked', 'camera_settings',
  'sky_clipped_pct', 'mean_brightness',
  'file_name', 'file_url', 'app_version'
];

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
  sh.setName('photos');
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
    if (!m.photo_id || !d.image) return json_({ ok: false, error: 'Missing data' });

    lock.waitLock(20000);
    // Already saved (the app retried after a lost reply)? Report success.
    if (findRow_(p, m.photo_id)) return json_({ ok: true, duplicate: true });

    const isPng = m.format === 'png';
    const name = String(m.file_name || m.photo_id).replace(/[^\w.-]/g, '_');
    const file = DriveApp.getFolderById(p.PHOTO_ID).createFile(
      Utilities.newBlob(Utilities.base64Decode(d.image), isPng ? 'image/png' : 'image/jpeg', name));

    const sh = SpreadsheetApp.openById(p.SHEET_ID).getSheetByName('photos');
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
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}

function findRow_(p, id) {
  const sh = SpreadsheetApp.openById(p.SHEET_ID).getSheetByName('photos');
  return sh.getRange(1, 2, Math.max(sh.getLastRow(), 1), 1)
    .createTextFinder(id).matchEntireCell(true).findNext();
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o))
    .setMimeType(ContentService.MimeType.JSON);
}
