const SPREADSHEET_ID = '1faTrjdlPBAc_lp6LixmatYjHkUGoKXPuhvW_WytdeEc';
const RSVP_SHEET_NAME = 'RSVP Responses';
const LIVE_WISHES_SHEET_NAME = 'Live Wishes';
const RSVP_HEADERS = [
  'Saved At (UTC)',
  'Guest Name',
  'RSVP Response',
  'Number of Guests',
  'Phone / Email',
  'Blessing',
  'Couple',
  'Submitted At (IST)',
  'Submitted At (UTC)'
];
const LIVE_WISHES_HEADERS = [
  'Wish ID',
  'Created At (UTC)',
  'Author',
  'Message'
];

function doGet(e) {
  if (e && e.parameter && e.parameter.action === 'wishes') {
    try {
      return jsonResponse({ success: true, wishes: getLiveWishes() });
    } catch (error) {
      console.error('Live wishes read failed:', error);
      return jsonResponse({ success: false, error: error.message });
    }
  }

  return jsonResponse({ success: true, message: 'RSVP sheet endpoint is ready.' });
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Missing RSVP submission.');
    }

    const submission = JSON.parse(e.postData.contents);
    if (submission.type === 'wish') {
      return saveLiveWish(submission);
    }
    if (submission.type && submission.type !== 'rsvp') {
      throw new Error('Unsupported submission type.');
    }

    const rsvp = submission;
    const responseOptions = [
      'Yes — Joyfully Attending',
      'Maybe — Still Confirming',
      'No — Regretfully Declines (Sending Love)'
    ];
    const name = safeCellText(rsvp.name, 200);
    const attendance = safeCellText(rsvp.attendance, 100);

    if (!name || !responseOptions.includes(attendance)) {
      throw new Error('Invalid RSVP name or response.');
    }

    const lock = LockService.getScriptLock();
    lock.waitLock(10000);
    try {
      const sheet = getOrCreateSheet(RSVP_SHEET_NAME, RSVP_HEADERS);

      sheet.appendRow([
        new Date(),
        name,
        attendance,
        safeCellText(rsvp.guests, 30),
        safeCellText(rsvp.contact, 500),
        safeCellText(rsvp.blessing, 2000),
        safeCellText(rsvp.couple, 200),
        safeCellText(rsvp.submittedAtIST, 100),
        safeCellText(rsvp.submittedAt, 100)
      ]);
    } finally {
      lock.releaseLock();
    }

    return jsonResponse({ success: true });
  } catch (error) {
    console.error('RSVP sheet save failed:', error);
    return jsonResponse({ success: false, error: error.message });
  }
}

function saveLiveWish(wish) {
  const id = safeCellText(wish.id, 200);
  const author = safeCellText(wish.author, 100);
  const message = safeCellText(wish.text, 2000);
  const createdAt = Number(wish.createdAt);

  if (!id || !author || !message) {
    throw new Error('A wish ID, author, and message are required.');
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sheet = getOrCreateSheet(LIVE_WISHES_SHEET_NAME, LIVE_WISHES_HEADERS);
    if (sheet.getLastRow() > 1) {
      const existing = sheet
        .getRange(2, 1, sheet.getLastRow() - 1, 1)
        .createTextFinder(id)
        .matchEntireCell(true)
        .findNext();
      if (existing) return jsonResponse({ success: true, duplicate: true });
    }

    sheet.appendRow([
      id,
      new Date(Number.isFinite(createdAt) && createdAt > 0 ? createdAt : Date.now()),
      author,
      message
    ]);
  } finally {
    lock.releaseLock();
  }

  return jsonResponse({ success: true });
}

function getLiveWishes() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(LIVE_WISHES_SHEET_NAME);
  if (!sheet || sheet.getLastRow() < 2) return [];

  const lastRow = sheet.getLastRow();
  const firstRow = Math.max(2, lastRow - 499);
  return sheet
    .getRange(firstRow, 1, lastRow - firstRow + 1, LIVE_WISHES_HEADERS.length)
    .getValues()
    .map(([id, createdAt, author, text]) => ({
      id: String(id || ''),
      createdAt: createdAt instanceof Date ? createdAt.getTime() : Number(createdAt) || 0,
      author: String(author || ''),
      text: String(text || '')
    }))
    .filter((wish) => wish.id && wish.author && wish.text)
    .sort((a, b) => a.createdAt - b.createdAt);
}

function getOrCreateSheet(sheetName, headers) {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(sheetName) || spreadsheet.insertSheet(sheetName);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(headers);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function safeCellText(value, maxLength) {
  const text = String(value == null ? '' : value).trim().slice(0, maxLength);
  return /^[=+\-@]/.test(text) ? `'${text}` : text;
}

function jsonResponse(value) {
  return ContentService
    .createTextOutput(JSON.stringify(value))
    .setMimeType(ContentService.MimeType.JSON);
}
