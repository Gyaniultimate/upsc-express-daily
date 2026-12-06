/**
 * EXPRESS UPSC — Hardened Google Drive Cloud Storage Bridge (Google Apps Script)
 *
 * Security Properties:
 * - Fail-closed authentication: rejects ALL requests unless SECRET_KEY (16+ chars) is set.
 * - POST-only API: doGet is disabled so passphrases are never sent in URL query strings.
 * - Constant-time passphrase comparison to reduce timing leaks.
 * - Payload validation, 2 MB size cap, and empty-wipe protection.
 * - Google Sheets formula-injection sanitization (escapes leading =, +, -, @).
 * - Generic error messages (no internal stack traces exposed).
 *
 * Setup (60 seconds):
 * 1. Visit https://script.new signed into your Google account.
 * 2. Paste this file into Code.gs.
 * 3. Set a strong passphrase (16+ chars) EITHER in Project Settings -> Script Properties
 *    as SECRET_KEY (recommended), OR in the SECRET_KEY constant below.
 * 4. Click Deploy -> New deployment -> Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 5. Copy the Web App URL (ends with /exec) and enter it + your passphrase into
 *    the "Storage & Google Drive Sync" modal on the EXPRESS UPSC website.
 *    (Never commit your /exec URL or passphrase to GitHub.)
 */

const FOLDER_NAME = 'UPSC_Express_Responses';
const SHEET_NAME = 'UPSC_Express_Master_Log';
const MAX_PAYLOAD_BYTES = 2 * 1024 * 1024; // 2 MB
const MIN_SECRET_LEN = 16;

// Recommended: leave blank here and store SECRET_KEY in Project Settings -> Script Properties.
// Or set a strong 16+ character random passphrase directly here before deploying.
const SECRET_KEY = '';

function jsonResponse_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function getConfiguredSecret_() {
  const propSecret = PropertiesService.getScriptProperties().getProperty('SECRET_KEY') || '';
  return (propSecret || SECRET_KEY || '').trim();
}

function timingSafeEqual_(a, b) {
  if (typeof a !== 'string' || typeof b !== 'string') return false;
  const maxLen = Math.max(a.length, b.length);
  let diff = a.length ^ b.length;
  for (let i = 0; i < maxLen; i++) {
    const ca = i < a.length ? a.charCodeAt(i) : 0;
    const cb = i < b.length ? b.charCodeAt(i) : 0;
    diff |= (ca ^ cb);
  }
  return diff === 0;
}

function isAuthorized_(providedSecret) {
  const configured = getConfiguredSecret_();
  // Fail-closed: refuse all traffic if passphrase is unset or too short
  if (!configured || configured.length < MIN_SECRET_LEN) return false;
  if (typeof providedSecret !== 'string' || providedSecret.length < MIN_SECRET_LEN) return false;
  return timingSafeEqual_(configured, providedSecret.trim());
}

function safeCell_(val) {
  if (val === null || val === undefined) return '';
  if (typeof val === 'number' || typeof val === 'boolean') return val;
  const s = String(val);
  // Prevent Google Sheets formula injection (=, +, -, @, tab, CR)
  if (/^[=+\-@\t\r]/.test(s)) return "'" + s;
  return s;
}

function isValidStore_(store) {
  if (!store || typeof store !== 'object' || Array.isArray(store)) return false;
  if (!Array.isArray(store.prelimsAttempts)) return false;
  if (!Array.isArray(store.mainsResponses)) return false;
  if (store.mainsDrafts !== undefined && (typeof store.mainsDrafts !== 'object' || Array.isArray(store.mainsDrafts))) return false;
  if (store.revisedPrelims !== undefined && (typeof store.revisedPrelims !== 'object' || Array.isArray(store.revisedPrelims))) return false;
  return true;
}

function getOrCreateFolder_() {
  const it = DriveApp.getFoldersByName(FOLDER_NAME);
  return it.hasNext() ? it.next() : DriveApp.createFolder(FOLDER_NAME);
}

function getOrCreateBackupFile_(folder) {
  const it = folder.getFilesByName('responses_store.json');
  if (it.hasNext()) return it.next();
  const initial = { prelimsAttempts: [], mainsResponses: [], mainsDrafts: {}, revisedPrelims: {} };
  return folder.createFile('responses_store.json', JSON.stringify(initial, null, 2), MimeType.PLAIN_TEXT);
}

function getOrCreateSheet_(folder) {
  const it = folder.getFilesByName(SHEET_NAME);
  if (it.hasNext()) return SpreadsheetApp.open(it.next());
  const ss = SpreadsheetApp.create(SHEET_NAME);
  const file = DriveApp.getFileById(ss.getId());
  folder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);

  const ps = ss.getActiveSheet();
  ps.setName('Prelims_Attempts');
  ps.appendRow([
    'Timestamp', 'Edition Date', 'Mode', 'Score', 'Max Score',
    'Correct', 'Wrong', 'Unattempted', 'Accuracy %', 'Time (s)'
  ]);

  const ms = ss.insertSheet('Mains_Answers');
  ms.appendRow([
    'Timestamp', 'Edition Date', 'Question ID', 'GS Paper', 'Marks',
    'Word Count', 'Self Score', 'Time (s)', 'Answer Text', 'Self Notes'
  ]);
  return ss;
}

function doGet() {
  // Disabled so credentials are never passed via URL query parameters
  return jsonResponse_({ ok: false, error: 'Method not allowed' });
}

function doPost(e) {
  try {
    if (!e || !e.postData || typeof e.postData.contents !== 'string') {
      return jsonResponse_({ ok: false, error: 'Invalid request' });
    }
    if (e.postData.contents.length > MAX_PAYLOAD_BYTES) {
      return jsonResponse_({ ok: false, error: 'Payload too large' });
    }

    const body = JSON.parse(e.postData.contents);
    if (!body || typeof body !== 'object') {
      return jsonResponse_({ ok: false, error: 'Invalid request' });
    }

    if (!isAuthorized_(body.secret)) {
      return jsonResponse_({ ok: false, error: 'Unauthorized' });
    }

    const action = body.action || 'push';
    const folder = getOrCreateFolder_();
    const file = getOrCreateBackupFile_(folder);

    if (action === 'pull') {
      const existing = JSON.parse(file.getBlob().getDataAsString() || '{}');
      return jsonResponse_({ ok: true, store: existing });
    }

    if (action === 'push') {
      const incoming = body.store;
      if (!isValidStore_(incoming)) {
        return jsonResponse_({ ok: false, error: 'Invalid payload schema' });
      }

      // Guard against accidental wipe from a fresh/empty browser unless allowEmpty is explicitly set
      const existing = JSON.parse(file.getBlob().getDataAsString() || '{}');
      const existingCount = (existing.prelimsAttempts?.length || 0) + (existing.mainsResponses?.length || 0);
      const incomingCount = incoming.prelimsAttempts.length + incoming.mainsResponses.length;
      if (existingCount > 0 && incomingCount === 0 && body.allowEmpty !== true) {
        return jsonResponse_({ ok: false, error: 'Refused empty overwrite of existing Drive data. Pull first.' });
      }

      const cleanStore = {
        prelimsAttempts: incoming.prelimsAttempts,
        mainsResponses: incoming.mainsResponses,
        mainsDrafts: incoming.mainsDrafts || {},
        revisedPrelims: incoming.revisedPrelims || {}
      };
      file.setContent(JSON.stringify(cleanStore, null, 2));

      if (body.event && typeof body.event === 'object') {
        const ss = getOrCreateSheet_(folder);
        if (body.event.type === 'prelims' && body.event.payload) {
          const a = body.event.payload;
          ss.getSheetByName('Prelims_Attempts').appendRow([
            safeCell_(a.submittedAt), safeCell_(a.editionDate), safeCell_(a.mode),
            safeCell_(a.score), safeCell_(a.maxScore), safeCell_(a.correct),
            safeCell_(a.wrong), safeCell_(a.unattempted), safeCell_(a.accuracy),
            safeCell_(a.timeTakenSec)
          ]);
        } else if (body.event.type === 'mains' && body.event.payload) {
          const m = body.event.payload;
          ss.getSheetByName('Mains_Answers').appendRow([
            safeCell_(m.savedAt), safeCell_(m.editionDate), safeCell_(m.questionId),
            safeCell_(m.gs), safeCell_(m.marks), safeCell_(m.wordCount),
            safeCell_(m.selfScore), safeCell_(m.timeSpentSec || 0),
            safeCell_(m.answerText), safeCell_(m.selfNotes)
          ]);
        }
      }

      return jsonResponse_({ ok: true, syncedAt: new Date().toISOString() });
    }

    return jsonResponse_({ ok: false, error: 'Unsupported action' });
  } catch (_err) {
    return jsonResponse_({ ok: false, error: 'Request failed' });
  }
}
