// Paste this into Extensions > Apps Script in your Google Sheet.
// Sheet layout (created automatically): A = Timestamp, B = Email

const SHEET_NAME = "Emails";
const EMAIL_RE = /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/;

function doPost(e) {
  const email = String((e && e.parameter && e.parameter.email) || "").trim().toLowerCase();
  if (!EMAIL_RE.test(email) || email.length > 254) {
    return out("invalid");
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let sheet = ss.getSheetByName(SHEET_NAME);
    if (!sheet) {
      sheet = ss.insertSheet(SHEET_NAME);
      sheet.appendRow(["Timestamp", "Email"]);
      sheet.setFrozenRows(1);
    }

    // skip duplicates
    const last = sheet.getLastRow();
    if (last > 1) {
      const existing = sheet.getRange(2, 2, last - 1, 1).getValues().flat();
      if (existing.indexOf(email) !== -1) return out("duplicate");
    }

    sheet.appendRow([new Date(), email]);
    return out("ok");
  } finally {
    lock.releaseLock();
  }
}

function out(text) {
  return ContentService.createTextOutput(text);
}
