/**
 * Asher's Card Vault: lets the website save changes to the Google Sheet.
 *
 * Actions: checkPasscode, setCondition, uploadPhoto, finishBatch.
 * Keep FAMILY_PASSCODE set to the family's secret code. It never goes in the website code.
 * After any change: Deploy > Manage deployments > pencil > Version: New version > Deploy.
 */

const SHEET_ID = '1byMsFsNUrkBGQwuXfRSl6G1jSsZx4cwTaWSBVsp0N3E';
const FAMILY_PASSCODE = 'CHANGE-ME';

const CONDITIONS = ['Near Mint', 'Lightly Played', 'Moderately Played', 'Heavily Played', 'Damaged'];
const CONDITION_COLUMN = 8; // Column H on the Cards tab

const INBOX_TAB = 'Inbox';
const INBOX_FOLDER = 'Card Vault Inbox';
const MAX_WRONG_TRIES = 5;
const LOCK_MINUTES = 60;

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents || '{}');
    const gate = checkPass(data.passcode);
    if (gate) return reply(gate);

    if (data.action === 'checkPasscode') return reply({ ok: true });
    if (data.action === 'setCondition') return reply(setCondition(data));
    if (data.action === 'uploadPhoto') return reply(uploadPhoto(data));
    if (data.action === 'finishBatch') return reply(finishBatch(data));

    return reply({ ok: false, error: 'Unknown request.' });
  } catch (err) {
    return reply({ ok: false, error: 'Something went wrong: ' + err.message });
  }
}

// Blocks everyone for an hour after too many wrong passcodes in a row, so a short code can't be guessed.
function checkPass(passcode) {
  const props = PropertiesService.getScriptProperties();
  const lockUntil = Number(props.getProperty('lockUntil') || 0);
  if (Date.now() < lockUntil) return { ok: false, error: 'Too many wrong tries. Try again in an hour.' };
  if (passcode !== FAMILY_PASSCODE) {
    const fails = Number(props.getProperty('wrongTries') || 0) + 1;
    if (fails >= MAX_WRONG_TRIES) {
      props.setProperty('lockUntil', String(Date.now() + LOCK_MINUTES * 60000));
      props.setProperty('wrongTries', '0');
      return { ok: false, error: 'Too many wrong tries. Try again in an hour.' };
    }
    props.setProperty('wrongTries', String(fails));
    return { ok: false, error: 'That passcode is not right.' };
  }
  props.setProperty('wrongTries', '0');
  return null;
}

function setCondition(data) {
  if (CONDITIONS.indexOf(data.condition) < 0) return { ok: false, error: 'Unknown condition.' };
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = ss.getSheetByName('Cards');
  const lastRow = sheet.getLastRow();
  const ids = sheet.getRange(2, 1, lastRow - 1, 1).getValues().map(function (r) { return String(r[0]); });
  const index = ids.indexOf(String(data.id));
  if (index < 0) return { ok: false, error: 'Card not found.' };

  const cell = sheet.getRange(index + 2, CONDITION_COLUMN);
  const before = cell.getValue();
  if (before === data.condition) return { ok: true, unchanged: true };
  cell.setValue(data.condition);

  // Keep a record of every change, so the price check knows to reprice the card.
  const log = ss.getSheetByName('Change Log') || ss.insertSheet('Change Log');
  if (log.getLastRow() === 0) log.appendRow(['When', 'Card ID', 'What changed', 'Before', 'After', 'Repriced?']);
  log.appendRow([new Date(), data.id, 'Condition', before, data.condition, 'No']);
  return { ok: true };
}

// Saves one photo to the Drive inbox folder and logs it on the Inbox tab.
function uploadPhoto(data) {
  const batch = String(data.batch || '').replace(/[^A-Za-z0-9-]/g, '').slice(0, 40);
  if (!batch) return { ok: false, error: 'Missing batch.' };
  const b64 = String(data.image || '').replace(/^data:image\/\w+;base64,/, '');
  if (!b64) return { ok: false, error: 'No photo came through.' };
  if (b64.length > 8 * 1024 * 1024) return { ok: false, error: 'That photo is too big.' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const tab = inboxTab();
    const n = tab.getDataRange().getValues().filter(function (r) { return r[1] === batch; }).length + 1;
    const blob = Utilities.newBlob(Utilities.base64Decode(b64), 'image/jpeg', batch + '_' + n + '.jpg');
    const file = inboxFolder().createFile(blob);
    tab.appendRow([new Date(), batch, n, file.getUrl(), file.getId(), 'Uploaded', '']);
    return { ok: true, count: n };
  } finally {
    lock.releaseLock();
  }
}

// Marks a batch as ready, so the next inbox check identifies and prices the cards.
function finishBatch(data) {
  const batch = String(data.batch || '');
  const tab = inboxTab();
  const rows = tab.getDataRange().getValues();
  let count = 0;
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][1] === batch && rows[i][5] === 'Uploaded') { tab.getRange(i + 1, 6).setValue('Ready'); count++; }
  }
  return { ok: true, count: count };
}

function inboxTab() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let tab = ss.getSheetByName(INBOX_TAB);
  if (!tab) {
    tab = ss.insertSheet(INBOX_TAB);
    tab.appendRow(['Uploaded', 'Batch', 'Photo #', 'Photo link', 'File ID', 'Status', 'Notes']);
    tab.setFrozenRows(1);
  }
  return tab;
}

function inboxFolder() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('inboxFolderId');
  if (id) { try { return DriveApp.getFolderById(id); } catch (e) {} }
  const found = DriveApp.getFoldersByName(INBOX_FOLDER);
  const folder = found.hasNext() ? found.next() : DriveApp.createFolder(INBOX_FOLDER);
  props.setProperty('inboxFolderId', folder.getId());
  return folder;
}

// Run once from the editor to approve the Drive permission and create the Inbox tab and folder.
function setupInbox() {
  inboxTab();
  inboxFolder();
}

function doGet() {
  return reply({ ok: true, message: 'Card Vault helper is running.' });
}

function reply(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
