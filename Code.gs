/**
 * Google Sheets backend for RSS Editor <-> Reader sync
 * Sheet auto-initializes on first request.
 */

const SHEET_NAME = 'NewsItems';
const HEADERS = ['id', 'title', 'link', 'description', 'pubDate', 'source', 'category', 'thumbnail', 'addedAt'];

function getSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function createJsonResponse(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * GET endpoint: returns all curated news items
 * Optional query param: ?category=Top%20Stories
 */
function doGet(e) {
  try {
    const sheet = getSheet();
    const values = sheet.getDataRange().getValues();
    const categoryFilter = e && e.parameter && e.parameter.category ? e.parameter.category.trim() : '';

    if (values.length <= 1) {
      return createJsonResponse({ status: 'ok', items: [] });
    }

    const headers = values[0];
    const items = [];

    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      if (!row[0] && !row[1]) continue;

      const obj = {};
      headers.forEach((h, idx) => {
        obj[h] = row[idx];
      });

      if (!categoryFilter || categoryFilter === 'All' || obj.category === categoryFilter) {
        items.push(obj);
      }
    }

    // Return newest curated items first
    items.reverse();

    return createJsonResponse({ status: 'ok', items: items });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  }
}

/**
 * POST endpoint: add or delete a curated news item
 * Accepts JSON body sent with Content-Type: text/plain (avoids CORS preflight)
 */
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const body = JSON.parse(e.postData.contents);
    const action = body.action || 'add';
    const sheet = getSheet();

    if (action === 'add') {
      const item = body.item || {};
      const link = String(item.link || '').trim();
      const category = String(item.category || 'General').trim();

      // Prevent duplicate link in the same category
      const existing = sheet.getDataRange().getValues();
      for (let i = 1; i < existing.length; i++) {
        if (existing[i][2] === link && existing[i][6] === category) {
          return createJsonResponse({ status: 'exists', message: 'Item already in this category.' });
        }
      }

      const id = 'news_' + new Date().getTime() + '_' + Math.floor(Math.random() * 1000);
      const row = [
        id,
        String(item.title || '').trim(),
        link,
        String(item.description || '').trim(),
        String(item.pubDate || '').trim(),
        String(item.source || '').trim(),
        category,
        String(item.thumbnail || '').trim(),
        new Date().toISOString()
      ];

      sheet.appendRow(row);
      return createJsonResponse({ status: 'ok', message: 'Added to ' + category, id: id });
    }

    if (action === 'delete') {
      const targetId = String(body.id || '').trim();
      const rows = sheet.getDataRange().getValues();
      for (let i = rows.length - 1; i >= 1; i--) {
        if (String(rows[i][0]) === targetId) {
          sheet.deleteRow(i + 1);
          return createJsonResponse({ status: 'ok', message: 'Deleted item.' });
        }
      }
      return createJsonResponse({ status: 'error', message: 'Item not found.' });
    }

    return createJsonResponse({ status: 'error', message: 'Unknown action: ' + action });
  } catch (err) {
    return createJsonResponse({ status: 'error', message: err.toString() });
  } finally {
    lock.releaseLock();
  }
}
