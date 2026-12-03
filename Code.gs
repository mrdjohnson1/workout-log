/**
 * Workout Log: Google Sheets sync and Google Drive backups
 * Paste this whole file into Extensions > Apps Script of your Google Sheet.
 * 1. Change SYNC_KEY below to your own secret phrase (letters, numbers and dashes, 12+ characters).
 * 2. Save. In the function menu at the top choose "setup", click Run, and approve the permissions.
 *    This creates the "Workout Log Backups" folder in your Drive and the noon and midnight schedule.
 * 3. Deploy > New deployment > Web app. Execute as: Me. Who has access: Anyone.
 *    (Already deployed? Deploy > Manage deployments > pencil > Version: New version > Deploy.)
 * 4. Copy the Web app URL (ends in /exec) and your key into the app's Sync section.
 */
const SYNC_KEY = 'CHANGE-ME-to-your-own-key';

const TIME_ZONE = 'America/New_York';      // time zone for the backup schedule and file names
const BACKUP_HOURS = [0, 12];              // midnight and noon (Google runs it within that hour)
const BACKUP_FOLDER = 'Workout Log Backups';  // created in your Drive automatically
const DEFAULT_KEEP = 62;                   // backups kept (one backup = one .json and one .xlsx)

const DATA_SHEET = '_sync_data';   // hidden: the app's full saved data, in chunks
const XLSX_SHEET = '_sync_xlsx';   // hidden: the latest spreadsheet copy sent by the app
const LOG_SHEET = 'Workout log';   // readable copy of your workout log
const CHUNK = 40000;               // stays under the 50,000 character cell limit
const XMIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';

function doGet(e) { return handle_(e && e.parameter ? e.parameter : {}); }

function doPost(e) {
  let p = {};
  try { p = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'Bad request' }); }
  return handle_(p);
}

/* Run once from the editor: approves permissions, creates the folder and the daily schedule. */
function setup() {
  const props = PropertiesService.getScriptProperties();
  ensureSchedule_(props, true);
  const folder = folder_(props);
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const r = backup_(SpreadsheetApp.getActiveSpreadsheet(), props);
    Logger.log('Backups folder: ' + folder.getUrl());
    Logger.log(r.made ? 'First backup saved: ' + r.name : r.reason);
  } finally { lock.releaseLock(); }
}

/* Runs on the schedule. */
function scheduledBackup() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { backup_(SpreadsheetApp.getActiveSpreadsheet(), PropertiesService.getScriptProperties()); }
  finally { lock.releaseLock(); }
}

function handle_(p) {
  if (SYNC_KEY.indexOf('CHANGE-ME') === 0) return out_({ ok: false, error: 'Set SYNC_KEY in the script, then deploy a new version.' });
  if (p.key !== SYNC_KEY) return out_({ ok: false, error: 'Wrong sync key' });
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const props = PropertiesService.getScriptProperties();
    try { ensureSchedule_(props, false); } catch (err) { /* permissions not approved yet: run setup */ }
    const version = Number(props.getProperty('version') || 0);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const action = p.action || 'pull';
    const info = function () { return backupInfo_(props); };
    if (action === 'ping') return out_({ ok: true, version: version, updated: props.getProperty('updated') || null, backup: info() });
    if (action === 'pull') return out_({ ok: true, version: version, updated: props.getProperty('updated') || null, data: version ? readData_(ss, DATA_SHEET) : null, backup: info() });
    if (action === 'push') {
      if (Number(p.base || 0) !== version) {
        return out_({ ok: false, conflict: true, version: version, data: version ? readData_(ss, DATA_SHEET) : null });
      }
      if (typeof p.data !== 'string' || !p.data) return out_({ ok: false, error: 'No data' });
      writeData_(ss, DATA_SHEET, p.data);
      if (Array.isArray(p.rows) && Array.isArray(p.header)) writeLog_(ss, p.header, p.rows);
      const next = version + 1, now = new Date().toISOString();
      if (typeof p.xlsx === 'string' && p.xlsx) {
        writeData_(ss, XLSX_SHEET, p.xlsx);
        props.setProperty('xlsxVersion', String(next));
      }
      props.setProperty('version', String(next));
      props.setProperty('updated', now);
      return out_({ ok: true, version: next, updated: now });
    }
    if (action === 'backup') {
      const r = backup_(ss, props);
      r.ok = true; r.backup = info();
      return out_(r);
    }
    if (action === 'settings') {
      const keep = Math.max(1, Math.min(999, parseInt(p.keep, 10) || DEFAULT_KEEP));
      props.setProperty('keep', String(keep));
      const removed = prune_(folder_(props), keep);
      return out_({ ok: true, removed: removed, backup: info() });
    }
    return out_({ ok: false, error: 'Unknown action' });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Drive backups ---------- */

function ensureSchedule_(props, force) {
  const tag = 'v1:' + BACKUP_HOURS.join(',') + ':' + TIME_ZONE;
  if (!force && props.getProperty('schedule') === tag) return;
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'scheduledBackup') ScriptApp.deleteTrigger(t);
  });
  BACKUP_HOURS.forEach(function (h) {
    ScriptApp.newTrigger('scheduledBackup').timeBased().everyDays(1).atHour(h).inTimezone(TIME_ZONE).create();
  });
  props.setProperty('schedule', tag);
}

function folder_(props) {
  const id = props.getProperty('folderId');
  if (id) {
    try { const f = DriveApp.getFolderById(id); if (!f.isTrashed()) return f; } catch (err) { /* deleted: make a new one */ }
  }
  const f = DriveApp.createFolder(BACKUP_FOLDER);
  props.setProperty('folderId', f.getId());
  props.setProperty('folderUrl', f.getUrl());
  return f;
}

function backupFiles_(folder) {
  const list = [], it = folder.getFiles();
  while (it.hasNext()) {
    const f = it.next(), n = f.getName();
    if (/^WorkoutLog-backup-\d{4}-\d{2}-\d{2}-\d{4}\.(json|xlsx)$/.test(n)) list.push(f);
  }
  return list;
}

function backup_(ss, props) {
  const version = Number(props.getProperty('version') || 0);
  if (!version) return { made: false, reason: 'Nothing has synced yet, so there is nothing to back up.' };
  let st = null;
  try { st = JSON.parse(readData_(ss, DATA_SHEET)); } catch (err) { /* handled below */ }
  if (!st || !st.logs) return { made: false, reason: 'The synced data could not be read.' };
  const sig = hex_(Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(st.logs), Utilities.Charset.UTF_8));
  const folder = folder_(props);
  const keep = Number(props.getProperty('keep') || DEFAULT_KEEP);
  if (sig === props.getProperty('backupSig') && backupFiles_(folder).length) {
    prune_(folder, keep);
    return { made: false, reason: 'No changes since the last backup, so the last backup was kept.' };
  }
  const name = 'WorkoutLog-backup-' + Utilities.formatDate(new Date(), TIME_ZONE, 'yyyy-MM-dd-HHmm');
  const json = JSON.stringify({ app: 'workoutlog', v: 1, saved: new Date().toISOString(), logs: st.logs, ui: {} }, null, 1);
  replaceFile_(folder, name + '.json', Utilities.newBlob(json, 'application/json', name + '.json'));
  let note = '';
  if (props.getProperty('xlsxVersion') === String(version)) {
    const b64 = readData_(ss, XLSX_SHEET);
    replaceFile_(folder, name + '.xlsx', Utilities.newBlob(Utilities.base64Decode(b64), XMIME, name + '.xlsx'));
  } else {
    note = 'Only the .json was saved: the last sync came from a device without the latest app update.';
  }
  props.setProperty('backupSig', sig);
  props.setProperty('backupAt', new Date().toISOString());
  props.setProperty('backupName', name);
  const removed = prune_(folder, keep);
  return { made: true, name: name, note: note, removed: removed };
}

function replaceFile_(folder, name, blob) {
  const it = folder.getFilesByName(name);
  while (it.hasNext()) it.next().setTrashed(true);
  folder.createFile(blob);
}

/* keep the newest keep backups (a .json and .xlsx with the same time count as one); older ones go to Drive's trash */
function prune_(folder, keep) {
  const files = backupFiles_(folder), bases = {};
  files.forEach(function (f) { bases[f.getName().replace(/\.(json|xlsx)$/, '')] = true; });
  const order = Object.keys(bases).sort().reverse(), drop = {};
  order.slice(Math.max(1, keep)).forEach(function (b) { drop[b] = true; });
  files.forEach(function (f) {
    if (drop[f.getName().replace(/\.(json|xlsx)$/, '')]) f.setTrashed(true);
  });
  return Object.keys(drop).length;
}

function backupInfo_(props) {
  return {
    at: props.getProperty('backupAt') || null,
    name: props.getProperty('backupName') || null,
    keep: Number(props.getProperty('keep') || DEFAULT_KEEP),
    folder: props.getProperty('folderUrl') || null,
    scheduled: !!props.getProperty('schedule')
  };
}

function hex_(bytes) {
  return bytes.map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

/* ---------- storage ---------- */

function readData_(ss, name) {
  const sh = ss.getSheetByName(name);
  if (!sh || sh.getLastRow() < 1) return null;
  return sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(function (r) {
    const s = String(r[0]); return s.charAt(0) === '~' ? s.slice(1) : s;
  }).join('');
}

function writeData_(ss, name, text) {
  let sh = ss.getSheetByName(name);
  if (!sh) { sh = ss.insertSheet(name); sh.hideSheet(); }
  sh.clearContents();
  const rows = [];
  for (let i = 0; i < text.length; i += CHUNK) rows.push(['~' + text.slice(i, i + CHUNK)]);  // ~ keeps every chunk plain text
  sh.getRange(1, 1, rows.length, 1).setNumberFormat('@').setValues(rows);
}

function writeLog_(ss, header, rows) {
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) sh = ss.insertSheet(LOG_SHEET, 0);
  sh.clearContents();
  const all = [header].concat(rows.map(function (r) {
    return header.map(function (_, i) { return r[i] == null ? '' : r[i]; });
  }));
  sh.getRange(1, 1, all.length, header.length).setValues(all);
  sh.setFrozenRows(1);
}

function out_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}