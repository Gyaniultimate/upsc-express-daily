/**
 * EXPRESS UPSC — Google Drive Cloud Storage Bridge (Google Apps Script)
 *
 * Setup (60 seconds):
 * 1. Visit https://script.new signed into your Google account.
 * 2. Paste this entire file into Code.gs and save.
 * 3. Click Deploy -> New deployment -> Web app.
 *    - Execute as: Me
 *    - Who has access: Anyone
 * 4. Copy the Web App URL (ends with /exec) and paste it into the
 *    "Storage & Google Drive Sync" modal on the EXPRESS UPSC website.
 *
 * What it creates in your Google Drive:
 * - Folder: UPSC_Express_Responses
 *   - responses_store.json  (Full machine-readable backup for cross-device sync)
 *   - UPSC_Express_Master_Log (Google Sheet with Prelims_Attempts & Mains_Answers tabs)
 */

const FOLDER_NAME = 'UPSC_Express_Responses';
const SHEET_NAME = 'UPSC_Express_Master_Log';
const SECRET_KEY = ''; // Optional: set a passphrase matching the website modal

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

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    if (SECRET_KEY && body.secret !== SECRET_KEY) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid passphrase' }))
        .setMimeType(ContentService.MimeType.JSON);
    }

    const folder = getOrCreateFolder_();
    const file = getOrCreateBackupFile_(folder);
    const store = body.store || {};
    file.setContent(JSON.stringify(store, null, 2));

    if (body.event) {
      const ss = getOrCreateSheet_(folder);
      if (body.event.type === 'prelims') {
        const a = body.event.payload;
        ss.getSheetByName('Prelims_Attempts').appendRow([
          a.submittedAt, a.editionDate, a.mode, a.score, a.maxScore,
          a.correct, a.wrong, a.unattempted, a.accuracy, a.timeTakenSec
        ]);
      } else if (body.event.type === 'mains') {
        const m = body.event.payload;
        ss.getSheetByName('Mains_Answers').appendRow([
          m.savedAt, m.editionDate, m.questionId, m.gs, m.marks,
          m.wordCount, m.selfScore || '', m.timeSpentSec || 0, m.answerText, m.selfNotes || ''
        ]);
      }
    }

    return ContentService.createTextOutput(JSON.stringify({ ok: true, syncedAt: new Date().toISOString() }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function doGet(e) {
  try {
    const secret = (e && e.parameter && e.parameter.secret) || '';
    if (SECRET_KEY && secret !== SECRET_KEY) {
      return ContentService.createTextOutput(JSON.stringify({ ok: false, error: 'Invalid passphrase' }))
        .setMimeType(ContentService.MimeType.JSON);
    }
    const folder = getOrCreateFolder_();
    const file = getOrCreateBackupFile_(folder);
    const store = JSON.parse(file.getBlob().getDataAsString() || '{}');
    return ContentService.createTextOutput(JSON.stringify({ ok: true, store }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify({ ok: false, error: String(err) }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}
