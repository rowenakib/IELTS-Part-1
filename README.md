/**
 * IELTS Speaking Part 1 – recording receiver
 * Saves each student's recording to your Google Drive and logs it in a Google Sheet.
 *
 * Drive layout:   IELTS Part 1 Recordings / <Class> / <Topic> / Name_Class_Topic_Q1.webm
 * Log sheet:      "IELTS Part 1 Log" (in the same Drive folder) – one row per answer, with a link to the audio.
 *
 * Record-once rule: a student can send each question only once.
 * To let a student redo a question, delete their row in the log sheet.
 */

const FOLDER_NAME = 'IELTS Part 1 Recordings';
const SHEET_NAME = 'IELTS Part 1 Log';
const MAX_BYTES = 3 * 1024 * 1024; // 3 MB is far more than a 30-second answer needs

// Run this once from the editor (select "setup" and press Run) to create the folder and sheet
// and to give the script permission to use your Drive.
function setup() {
  const sheet = logSheet_();
  Logger.log('Folder: ' + rootFolder_().getUrl());
  Logger.log('Log sheet: ' + sheet.getParent().getUrl());
}

function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.action === 'status') {
    const name = keyPart_(p.name), cls = keyPart_(p.cls), topic = keyPart_(p.topic);
    if (!name || !cls || !topic) return json_({ ok: true, done: [] });
    const prefix = [name, cls, topic].join('|') + '|';
    const done = doneKeys_()
      .filter(k => k.indexOf(prefix) === 0)
      .map(k => Number(k.slice(prefix.length)));
    return json_({ ok: true, done: done });
  }
  return json_({ ok: true, message: 'IELTS recorder is running.' });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(25000);
  } catch (err) {
    return json_({ ok: false, error: 'busy' });
  }
  try {
    const d = JSON.parse(e.postData.contents);
    const name = String(d.name || '').trim().slice(0, 60);
    const cls = String(d.cls || '').trim().slice(0, 20);
    const topic = String(d.topic || '').trim().slice(0, 60);
    const q = Number(d.q);
    if (!name || !cls || !topic || !(q >= 1 && q <= 20) || !d.data) {
      return json_({ ok: false, error: 'missing' });
    }

    const key = [keyPart_(name), keyPart_(cls), keyPart_(topic), q].join('|');
    if (doneKeys_().indexOf(key) !== -1) return json_({ ok: false, error: 'already' });

    const bytes = Utilities.base64Decode(d.data);
    if (bytes.length > MAX_BYTES) return json_({ ok: false, error: 'too_big' });

    const mime = String(d.mime || 'audio/webm').split(';')[0];
    const ext = /mp4/.test(mime) ? 'm4a' : /ogg/.test(mime) ? 'ogg' : 'webm';
    const fileName = [filePart_(name), filePart_(cls), filePart_(topic), 'Q' + q].join('_') + '.' + ext;

    const folder = subFolder_(subFolder_(rootFolder_(), filePart_(cls)), filePart_(topic));
    const file = folder.createFile(Utilities.newBlob(bytes, mime, fileName));

    logSheet_().appendRow([
      new Date(), name, cls, topic, q,
      String(d.question || '').slice(0, 300),
      Math.round(Number(d.secs) || 0),
      file.getUrl(),
      key
    ]);
    return json_({ ok: true, file: fileName });
  } catch (err) {
    return json_({ ok: false, error: 'server', detail: String(err) });
  } finally {
    lock.releaseLock();
  }
}

/* ---------- helpers ---------- */

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Lower-case form used to match the same student, class and topic however they are typed.
// Turkish ı/İ and letters like ş, ç, ğ, ö, ü are matched with their plain forms (Yılmaz = YILMAZ = Yilmaz).
function keyPart_(s) {
  return filePart_(s).replace(/[İIı]/g, 'i').toLowerCase().normalize('NFD').replace(/\p{M}/gu, '');
}

// Safe for file and folder names: letters (any language), digits and hyphens.
function filePart_(s) {
  return String(s || '').trim().replace(/[^\p{L}\p{N}]+/gu, '-').replace(/^-+|-+$/g, '');
}

function rootFolder_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('folderId');
  if (id) {
    try { return DriveApp.getFolderById(id); } catch (err) { /* deleted – make a new one */ }
  }
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
  props.setProperty('folderId', folder.getId());
  return folder;
}

function subFolder_(parent, name) {
  const it = parent.getFoldersByName(name);
  return it.hasNext() ? it.next() : parent.createFolder(name);
}

function logSheet_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('sheetId');
  if (id) {
    try { return SpreadsheetApp.openById(id).getSheets()[0]; } catch (err) { /* deleted – make a new one */ }
  }
  const ss = SpreadsheetApp.create(SHEET_NAME);
  const sh = ss.getSheets()[0];
  sh.setName('Answers');
  sh.appendRow(['Time', 'Name', 'Class', 'Topic', 'Question no.', 'Question', 'Seconds', 'Recording', 'Key (do not edit)']);
  sh.setFrozenRows(1);
  sh.getRange('1:1').setFontWeight('bold');
  sh.hideColumns(9);
  const file = DriveApp.getFileById(ss.getId());
  file.moveTo(rootFolder_());
  props.setProperty('sheetId', ss.getId());
  return sh;
}

function doneKeys_() {
  const sh = logSheet_();
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 9, last - 1, 1).getValues().map(r => String(r[0]));
}

