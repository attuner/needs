/**
 * Google Sheets backend for RSS Editor <-> Reader sync
 * Includes server-side RSS proxy (bypasses browser CORS & proxy 403s)
 */

const SHEET_NAME = 'NewsItems';
const HEADERS = ['id', 'title', 'link', 'description', 'pubDate', 'source', 'category', 'thumbnail', 'addedAt'];
const RSS_CACHE_SECONDS = 600; // 10 minutes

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
 * Server-side RSS fetcher with caching to avoid rate limits and CORS errors
 */
function handleRssProxy(rawUrl) {
  const url = String(rawUrl || '').trim();
  if (!/^https?:\/\//i.test(url)) {
    return createJsonResponse({ status: 'error', message: 'Invalid RSS URL.' });
  }

  const cache = CacheService.getScriptCache();
  const cacheKey = 'rss_' + Utilities.base64EncodeWebSafe(url).slice(0, 180);
  const cachedXml = cache.get(cacheKey);
  if (cachedXml) {
    return createJsonResponse({ status: 'ok', xml: cachedXml, cached: true });
  }

  const response = UrlFetchApp.fetch(url, {
    muteHttpExceptions: true,
    followRedirects: true,
    headers: {
      'User-Agent': 'Mozilla/5.0 (compatible; RSSReader/1.0)',
      'Accept': 'application/rss+xml, application/xml, text/xml, */*'
    }
  });

  const code = response.getResponseCode();
  if (code < 200 || code >= 300) {
    return createJsonResponse({ status: 'error', message: 'Upstream RSS HTTP ' + code });
  }

  const xml = response.getContentText();
  if (xml && xml.length < 95000) {
    cache.put(cacheKey, xml, RSS_CACHE_SECONDS);
  }

  return createJsonResponse({ status: 'ok', xml: xml, cached: false });
}

/**
 * GET endpoint:
 * - ?action=rss&url=...  -> fetches RSS XML server-side
 * - (no action)          -> returns curated news items from Google Sheet
 */
function doGet(e) {
  try {
    if (e && e.parameter && e.parameter.action === 'rss') {
      return handleRssProxy(e.parameter.url);
    }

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
      const category = String(item.category || 'Updates').trim();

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
