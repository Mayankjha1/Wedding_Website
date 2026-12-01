const SPREADSHEET_ID = '1HM1TUCbVnyf46Cuo79v_bartwtyC_3a46vxnLZSj8Cw';
const LIVE_WISHES_SHEET_NAME = 'Live Wishes';
const LIVE_WISHES_HEADERS = ['Wish ID', 'Created At', 'Author', 'Message'];

function doGet(e) {
  if (!e || !e.parameter || e.parameter.action !== 'wishes') {
    return jsonResponse({ success: true, message: 'Live wishes endpoint is ready.' });
  }

  try {
    return jsonResponse({ success: true, wishes: getLiveWishes() });
  } catch (error) {
    console.error('Live wishes read failed:', error);
    return jsonResponse({ success: false, error: error.message });
  }
}

function doPost(e) {
  try {
    if (!e || !e.postData || !e.postData.contents) {
      throw new Error('Missing live-wish submission.');
    }

    const wish = JSON.parse(e.postData.contents);
    if (wish.type !== 'wish') {
      throw new Error('Unsupported live-wish submission type.');
    }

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
      const sheet = getOrCreateWishesSheet();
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
  } catch (error) {
    console.error('Live wish save failed:', error);
    return jsonResponse({ success: false, error: error.message });
  }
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
      author: String(author || '').trim(),
      text: String(text || '').trim()
    }))
    .filter((wish) => wish.id && wish.author && wish.text && wish.createdAt)
    .sort((a, b) => a.createdAt - b.createdAt);
}

function getOrCreateWishesSheet() {
  const spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = spreadsheet.getSheetByName(LIVE_WISHES_SHEET_NAME)
    || spreadsheet.insertSheet(LIVE_WISHES_SHEET_NAME);
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(LIVE_WISHES_HEADERS);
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
